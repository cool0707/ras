//! `ras --help` in English: the doc comments of the commands and options are Japanese; when
//! the display language is English the built command tree is rewritten with [`EN`].

use clap::builder::StyledStr;
use clap::Command;

/// The command tree with its help in the display language.
pub fn localize(cmd: Command) -> Command {
    if ras_i18n::is_ja() {
        cmd
    } else {
        translate(cmd)
    }
}

fn english(text: &StyledStr) -> Option<&'static str> {
    let text = text.to_string();
    EN.iter().find(|(ja, _)| *ja == text).map(|(_, en)| *en)
}

fn translate(mut cmd: Command) -> Command {
    if let Some(en) = cmd.get_about().and_then(english) {
        cmd = cmd.about(en);
    }
    if let Some(en) = cmd.get_long_about().and_then(english) {
        cmd = cmd.long_about(en);
    }
    cmd = cmd.mut_args(|mut arg| {
        if let Some(en) = arg.get_help().and_then(english) {
            arg = arg.help(en);
        }
        if let Some(en) = arg.get_long_help().and_then(english) {
            arg = arg.long_help(en);
        }
        arg
    });
    let names: Vec<String> = cmd
        .get_subcommands()
        .map(|s| s.get_name().to_string())
        .collect();
    for name in names {
        cmd = cmd.mut_subcommand(name, translate);
    }
    cmd
}

/// (the Japanese of a doc comment, its English).
const EN: &[(&str, &str)] = &[
    // RAS on web
    ("RAS on web で動かせるよう、テスト以外のソースをブックに埋め込む（ras.toml の pack.web = true と同じ）", "Embed the sources other than the tests in the workbook so that RAS on web can run it (the same as pack.web = true in ras.toml)"),
    ("ras.toml の pack.web = true を打ち消し、埋め込まれたソースを取り除く", "Override pack.web = true of ras.toml and remove the embedded sources"),
    ("VBA の代わりに、ras pack --web で埋め込んだソースをプロジェクトとして取り出す", "Instead of the VBA, extract the sources ras pack --web embedded as a project"),
    ("--web の取り出し先のフォルダー（省略時はブックと同じフォルダーの <ブック名>/）", "The folder --web extracts into (when omitted, <workbook name>/ in the workbook's folder)"),
    // ras
    ("RAS: TypeScript ライクな構文から VBA へトランスパイルする Better VBA", "RAS: a better VBA, transpiled to VBA from a TypeScript-like syntax"),
    ("プロジェクトのルート（ras.toml のあるディレクトリ）。省略時はカレントディレクトリから上へ探す", "The root of the project (the directory with ras.toml). Searched upward from the current directory when omitted"),
    ("診断（エラー・警告）の出力形式。json は 1 行 1 件の JSON（コード・重大度・メッセージ・範囲・修正内容）を標準出力に出す", "The format of the diagnostics (errors, warnings). json writes one JSON object per line (code, severity, message, range, fixes) to the standard output"),
    ("ras.toml と雛形を生成する", "Create ras.toml and a project skeleton"),
    ("作成先ディレクトリ", "The directory to create the project in"),
    ("空のマクロ有効ブックも作成する（例: --workbook Book.xlsm）", "Also create an empty macro-enabled workbook (e.g. --workbook Book.xlsm)"),
    ("型定義の API（シグネチャ・説明・VBA での名前・Excel 互換レイヤーで使えるか）を表示する", "Show the API of the type definitions (the signature, description, VBA name and whether the Excel stand-in has it)"),
    ("引く名前（Range.find、Excel.Worksheet、msgBox、xlUp、path.join など。大文字小文字は区別しない）", "The name to look up (Range.find, Excel.Worksheet, msgBox, xlUp, path.join…; case-insensitive)"),
    ("Excel 互換レイヤーが再現するオブジェクトのメンバーごとの対応状況の一覧を Markdown（--json で JSON Lines）で出力する", "Write the list of the members of the objects the Excel stand-in models and whether it has each, as Markdown (JSON Lines with --json)"),
    ("JSON で出力する", "Write JSON"),
    ("CSV・JSON から新しいブックを作る（シートの名前とコード名はプロジェクトのブックに合わせる。テスト・デバッグの入力のため。Excel は不要）", "Make a new workbook from CSV / JSON files (the sheet names and code names follow the project's workbook; an input for tests and debugging; no Excel needed)"),
    ("作るブック（.xlsx / .xlsm）", "The workbook to make (.xlsx / .xlsm)"),
    ("シートとその中身（例: --sheet 売上=data/sales.csv、--sheet Sheet2=data/master.json。シート名かコード名。ファイルを省くと空のシート）", "A sheet and its contents (e.g. --sheet Sales=data/sales.csv, --sheet Sheet2=data/master.json; a sheet name or code name; without a file, an empty sheet)"),
    ("シートの構成を合わせるブック（省略時は ras.toml の project.workbook。--no-template で合わせない）", "The workbook whose sheets to follow (project.workbook of ras.toml when omitted; not with --no-template)"),
    ("プロジェクトのブックのシートを使わず、--sheet のシートだけで作る", "Make only the sheets of --sheet, not those of the project's workbook"),
    ("既にあるファイルを置き換える", "Replace a file that exists"),
    ("関数の引数（引数のある関数・@udf を呼ぶ。複数指定すると順に。引数の型に変換する。byref の引数は実行後の値も表示する）", "An argument of the function (calls a function with parameters or a @udf; repeat for each in order; converted to the parameter's type; byref arguments are shown after the run)"),
    ("利用者の操作でイベントを起こす（@on のハンドラを動かす。複数指定すると順に。関数の後に行う）: open、activate:シート、select:シート!A1、enter:シート!A1=値、double-click:シート!A1、right-click:シート!A1、click:シート!図形・コントロールの名前", "Raise events by what the user does (runs the @on handlers; repeat for several, in order; after the function): open, activate:Sheet, select:Sheet!A1, enter:Sheet!A1=value, double-click:Sheet!A1, right-click:Sheet!A1, click:Sheet!name of a shape or control"),
    ("型・列挙型・モジュールのメンバーの一覧を表示する", "List the members of a type, enum or module"),
    ("型チェック・リントのみ行う", "Only type-check and lint"),
    ("機械的に直せる警告（Excel / VBA のメンバー名の大文字小文字など）をソースに書き戻す", "Write the fixes of mechanically fixable warnings (the case of Excel / VBA member names and the like) back to the sources"),
    ("stand-in: RAS 上の実行（ras run・ras test・Excel を使わないデバッグ実行）の Excel 互換レイヤーで使えないものも警告する", "stand-in: also warn about what the Excel stand-in of the runs on RAS (ras run, ras test, debugging without Excel) cannot do"),
    ("VBA ファイルを build/ に出力する（--target js でデバッグ実行用のファイルを build/debug/ に出力する）", "Write the VBA files to build/ (--target js writes the debug build to build/debug/)"),
    ("出力形式（vba: VBA モジュール / js: デバッグ実行用のファイルとソースマップ）", "The output (vba: VBA modules / js: the debug build and its source maps)"),
    ("変更を監視して再ビルドする（ブックが Excel で開いていればライブ同期、閉じていればオフライン書き込みを行う）", "Watch for changes and rebuild (live sync when the workbook is open in Excel, offline write when it is closed)"),
    ("Excel を起動せず、ブックファイル内の VBA プロジェクトを直接書き換える", "Write the VBA project inside the workbook file directly, without starting Excel"),
    ("対象ブック（省略時は ras.toml の project.workbook）", "The workbook (project.workbook of ras.toml when omitted)"),
    (".xlsx を .xlsm に変換して出力する（元ファイルは書き換えない）", "Convert an .xlsx to .xlsm (the original file is not changed)"),
    ("出力先（省略時は対象ブックを置き換える）", "The output file (the workbook is replaced when omitted)"),
    ("VBE 上で編集された RAS 管理モジュール（ドリフト）を上書きする", "Overwrite RAS-managed modules edited in the VBE (drift)"),
    ("画面に表示しない Excel を起動して、その Excel から書き込む（Windows のみ。ブックのマクロは実行しない）", "Start a hidden Excel and write through it (Windows only; the workbook's macros do not run)"),
    ("Excel を起動せず、ブックファイルから VBA ソースを vba/ に取り出す", "Extract the VBA source from the workbook file into vba/, without starting Excel"),
    ("ソースを整形する", "Format the sources"),
    ("対象ファイル（省略時は src/ 以下のすべての .ras）", "The files (all .ras files under src/ when omitted)"),
    ("書き換えず、整形が必要なファイルがあれば失敗する", "Do not rewrite; fail if any file needs formatting"),
    ("ユーザーフォーム（forms/<Name>.form.json と forms/<Name>.ras）を扱う", "Work with user forms (forms/<Name>.form.json and forms/<Name>.ras)"),
    ("関数を Excel を使わずに RAS 上で実行し、出力・エラー・変更されたセルを表示する", "Run a function on RAS without Excel and show its output, errors and changed cells"),
    ("構文と Excel の操作の早見表（TypeScript との違い、型、関数、エラー処理、テスト、コマンド）を表示する", "Show the cheat sheet of the syntax and of working with Excel (differences from TypeScript, types, functions, error handling, tests, commands)"),
    ("エラー・警告のコード（E0301 など）の説明、典型的な原因、直し方を表示する", "Explain an error or warning code (E0301 and so on): what it means, its usual causes and how to fix it"),
    ("コード（省略するとコードの一覧）", "The code (the list of codes when omitted)"),
    ("テスト（test/**/*.test.ras）を Excel を使わずに RAS 上で実行する", "Run the tests (test/**/*.test.ras) on RAS without Excel"),
    ("ブックの中身をテキストで見る・比べる（Excel は不要）", "Look at and compare the contents of workbooks as text (no Excel needed)"),
    ("シートの追加・複製・削除・名前の変更を、ブックと objects/ のファイルに一緒に行う", "Add, copy, remove and rename sheets, in the workbook and the files of objects/ together"),
    ("シートの追加・複製・削除・名前の変更を、ブックと objects/ のファイルに一緒に行う\n\nプロジェクトのブックのシートはこのコマンドで変える。ras book edit --op の sheet はブックだけを変えるので、objects/ にファイルの無いブック（テスト用のブックなど）に使う", "Add, copy, remove and rename sheets, in the workbook and the files of objects/ together\n\nChange the sheets of the project's workbook with this command. The sheet edit of ras book edit --op changes only the workbook: use it for workbooks without files in objects/ (such as those of tests)"),
    // ras excel
    ("Excel を起動してプロジェクトの関数を実行する・VBA をコンパイルする（ブックのコピーで行う。Windows のみ）", "Start Excel to run a function of the project or to compile its VBA (on a copy of the workbook; Windows only)"),
    ("プロジェクトをブックのコピーに書き込み、Excel で関数を実行する（ダイアログを読み取って応答し、エラーの位置を .ras で示し、変更されたブックとの差分を表示する。Windows のみ）", "Write the project into a copy of the workbook and run a function in Excel (reads and answers the dialogs, shows where errors happened in the .ras sources, and shows what changed in the workbooks; Windows only)"),
    ("実行する関数（Module.func または func）", "The function to run (Module.func or func)"),
    ("関数に渡す引数（整数・true / false はその型で、それ以外は文字列で渡す）", "The arguments of the function (integers and true / false are passed as such, anything else as a string)"),
    ("Excel の画面を表示する", "Show the window of Excel"),
    ("結果を JSON で標準出力に出す", "Write the result to the standard output as JSON"),
    ("ブックの VBE 上で編集された RAS 管理モジュール（ドリフト）と同名の手書きモジュールを上書きする", "Overwrite the RAS-managed modules edited in the VBE of the workbook (drift) and the hand-written modules of the same name"),
    ("これより長くかかったら Excel を終了させる（秒、0 で無制限）", "End Excel when it takes longer than this (seconds; 0: no limit)"),
    ("終了後も Excel を閉じずに残す（--visible と使う）", "Leave Excel open afterwards (with --visible)"),
    ("プロジェクトをブックのコピーに書き込み、Excel の VBE で VBA をコンパイルする（コンパイル エラーの位置を .ras で示す。Windows のみ）", "Write the project into a copy of the workbook and compile its VBA in the VBE of Excel (shows where compile errors are in the .ras sources; Windows only)"),
    ("元のマクロのブックと、プロジェクトを書き込んだブックで同じ関数を同じ引数で実行し、結果のブック・戻り値・ダイアログを比べる（移植の確認。Windows のみ）", "Run the same function with the same arguments in the workbook of the original macro and in the workbook with the project written into it, and compare the resulting workbooks, return values and dialogs (to check a port; Windows only)"),
    ("比べる元のブック（そのマクロのまま実行する）", "The original workbook to compare with (run with its own macros)"),
    ("元のブックで実行するマクロ（省略時は実行する関数と同じ名前）", "The macro to run in the original workbook (the name of the function when omitted)"),
    ("比べないセル（シート名、または シート名!A1:C3。繰り返し指定できる）", "Cells not to compare (a sheet name, or sheet!A1:C3; can be repeated)"),
    ("スナップショット（toMatchSnapshot）を記録し直し、使われていないものを削除する", "Record the snapshots (toMatchSnapshot) again and remove the unused ones"),
    ("レシピ（JSON）に従って、元のブックを書き換えたサンプルのブックをまとめて作る（テストの入力を作るため。Excel は不要）", "Make sample workbooks by editing a source workbook as a recipe (JSON) says (inputs for tests; no Excel needed)"),
    ("レシピのファイル（`source` と `samples`。パスはレシピのフォルダー基準）", "The recipe file (`source` and `samples`; paths relative to the folder of the recipe)"),
    ("作り直さずに、サンプルのファイルがレシピどおりかを確かめる（違えば終了コード 1）", "Check, without making them again, that the sample files are as the recipe makes them (exit code 1 when not)"),
    ("作るサンプル（出力のファイル名。複数指定できる。省略時はすべて）", "The samples to make (output file names; can be repeated; all when omitted)"),
    ("LSP サーバとして起動する（VS Code 拡張から呼ばれる）", "Start as a language server (called by the VS Code extension)"),
    ("Excel で開いているブックの VBA プロジェクトへ、モジュールとユーザーフォームを 1 回だけ反映する（ライブ同期。Windows のみ）", "Write the modules and user forms once into the VBA project of the workbook open in Excel (live sync; Windows only)"),
    ("VBE 上で編集された RAS 管理モジュール（ドリフト）と、同名の手書きモジュール・VBE で作ったフォームを上書きする", "Overwrite RAS-managed modules edited in the VBE (drift), and hand-written modules and forms made in the VBE of the same name"),
    ("ブックの手書きの VBA を vba/ に取り込む（Excel → ローカル。保存されたブックのファイルを読む）", "Take the hand-written VBA of the workbook into vba/ (Excel → local files; reads the saved workbook file)"),
    ("Excel の「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にする（ライブ同期に必要。Windows のみ）", "Turn on Excel's \"Trust access to the VBA project object model\" (the live sync needs it; Windows only)"),
    ("確認せずに設定する", "Change the setting without asking"),
    ("今の設定を表示するだけで、変えない", "Only show the current setting, without changing it"),
    ("設定を無効に戻す", "Turn the setting off again"),
    ("COM タイプライブラリ（.tlb、またはタイプライブラリを持つ .dll / .olb / .ocx / .exe）から型定義（.d.ras）を生成する", "Generate type definitions (.d.ras) from a COM type library (a .tlb, or a .dll / .olb / .ocx / .exe that has one)"),
    ("タイプライブラリのファイル", "The type library file"),
    ("書き込むファイル（既定: プロジェクトの types/<ライブラリ名>.d.ras）", "The file to write (default: types/<library name>.d.ras of the project)"),
    ("ファイルに書かず、標準出力に出す", "Print to standard output instead of writing a file"),
    ("新しいユーザーフォームの雛形（forms/<Name>.form.json とコードビハインド forms/<Name>.ras）を作る", "Create a new user form (forms/<Name>.form.json and the code-behind forms/<Name>.ras)"),
    ("フォーム名（VBA の識別子）", "The form name (a VBA identifier)"),
    ("forms/ のユーザーフォームを検査する（ブックへの書き込みと同じ生成まで行う）", "Check the user forms of forms/ (as far as generating them as for writing the workbook)"),
    ("ブックにあるユーザーフォームを forms/ に取り出す（デザイン・コード・Image の画像）", "Extract the user forms of the workbook into forms/ (design, code, pictures of Images)"),
    ("取り出すフォーム名（省略時はブックのすべてのフォーム）", "The forms to extract (all forms of the workbook when omitted)"),
    ("forms/ に既にあるファイルを置き換える", "Replace files that already exist in forms/"),
    ("最適化レベル既定 2、行番号（Erl）なしでビルドする", "Build with optimization level 2 by default and without line numbers (Erl)"),
    ("最適化レベル（0: 展開なし / 1: ループ内自動展開 / 2: 積極的）", "The optimization level (0: no inlining / 1: automatic inlining in loops / 2: aggressive)"),
    ("生成 VBA に行番号を付ける / 付けない（既定は ras.toml の build.erl）", "Whether the generated VBA has line numbers (build.erl of ras.toml by default)"),
    // ras run
    ("実行する関数（`Module.proc`。モジュール名を省いた `proc` も、1 つに決まれば使える）", "The function to run (`Module.proc`; `proc` without the module name works when it is unambiguous)"),
    ("実行できる関数の一覧を出力する", "List the functions that can be run"),
    ("結果を JSON で出力する", "Write the result as JSON"),
    ("msgBox の応答（vbYes など。複数指定すると表示された順に使う。指定がなければ vbOK）", "The answer to msgBox (vbYes and so on; several are used in the order shown; vbOK when not given)"),
    ("inputBox の応答（複数指定すると表示された順に使う。指定がなければ既定値、既定値もなければキャンセル）", "The answer to inputBox (several are used in the order shown; when not given, the default value, or Cancel without one)"),
    ("getOpenFilename の応答（ファイルのパス。false でキャンセル）", "The answer to getOpenFilename (a file path; false for Cancel)"),
    ("getSaveAsFilename の応答（ファイルのパス。false でキャンセル）", "The answer to getSaveAsFilename (a file path; false for Cancel)"),
    ("MsgBox の応答（vbYes など。表示された順に使う。指定がなければ既定の応答）", "The answer to MsgBox (vbYes and so on; used in the order shown; the default answer when not given)"),
    ("InputBox・Application.InputBox の応答（入力する文字列。表示された順に使い、OK を押す）", "The answer to InputBox and Application.InputBox (the text to type; used in the order shown, then OK is pressed)"),
    ("ファイルを開くダイアログ（GetOpenFilename・FileDialog）の応答（パス。表示された順に使い、開くを押す。false でキャンセル）", "The answer to an open dialog (GetOpenFilename, FileDialog): a path, used in the order shown, then Open is pressed; false cancels"),
    ("名前を付けて保存するダイアログ（GetSaveAsFilename など）の応答（パス。表示された順に使い、保存を押す。false でキャンセル）", "The answer to a save dialog (GetSaveAsFilename and the like): a path, used in the order shown, then Save is pressed; false cancels"),
    ("dialog モジュールの choose / Dialog.show() の応答（押すボタン、または 見出し=値|…|ボタン。複数指定すると表示された順に使う）", "The answer to choose / Dialog.show() of the dialog module (the button to press, or label=value|…|button; several are used in the order shown)"),
    ("手書き VBA（application.run で呼ぶマクロ）を RAS の関数で置き換える（例: --replace-run Legacy=Mocks.legacy）", "Replace hand-written VBA (a macro called with application.run) with a RAS function (e.g. --replace-run Legacy=Mocks.legacy)"),
    ("COM オブジェクト（createObject / new）を RAS のクラスで置き換える（例: --replace-object ADODB.Connection=Mocks.FakeConnection）", "Replace a COM object (createObject / new) with a RAS class (e.g. --replace-object ADODB.Connection=Mocks.FakeConnection)"),
    ("実行後のブックをグリッドで表示する HTML（build/view/）を作る。変更されたセルを強調する", "Make an HTML page (build/view/) that shows the workbook after the run as a grid, with the changed cells highlighted"),
    ("変更されたセルの差分を出力しない", "Do not print the changed cells"),
    ("プロジェクトの代わりに、ブック（.xlsm など）の VBA を RAS に変換して実行する（試験的。変換できない文は、そこでエラーになる）", "Instead of a project, convert the VBA of a workbook (.xlsm and so on) to RAS and run it (experimental; a statement that cannot be converted raises an error there)"),
    ("--vba で変換したプロジェクトを書き出すフォルダー（省略時は一時フォルダー）", "The folder to write the project converted with --vba to (a temporary folder when omitted)"),
    // ras test
    ("実行するテストファイル（またはフォルダー）。省略時はすべてのテストファイル", "The test files (or folders) to run. All test files when omitted"),
    ("フルネーム（describe > test）に指定した文字列を含むテストだけを実行する", "Run only the tests whose full name (describe > test) contains this text"),
    ("実行せずにテストの一覧を出力する", "List the tests without running them"),
    ("出力の形式", "The output format"),
    ("変更を監視して、影響するテストファイルを実行し直す", "Watch for changes and run the affected test files again"),
    ("テストファイルを実行する Node をインスペクター付きで起動し、デバッガーが接続するまで最初の行で止める（タイムアウトは無効になる）", "Start the Node that runs each test file with the inspector, and wait at its first line until a debugger attaches (the timeout is turned off)"),
    ("RAS 上ではなく、起動した Excel で実行する（ブックのコピーにプロジェクトを書き込み、テストごとに開き直す。Windows のみ）", "Run in an Excel started for it instead of on RAS (the project is written into a copy of the workbook, reopened for each test; Windows only)"),
    ("test.only と、置き換えていないダイアログをエラーにする", "Make test.only and dialogs that are not replaced errors"),
    ("テストファイルを 1 つずつ実行する（既定では、Excel 互換レイヤーで実行するとき、複数のファイルを並行して実行する）", "Run the test files one at a time (by default, on the Excel stand-in, several files run in parallel)"),
    ("失敗が N 件になったら打ち切る", "Stop after N failures"),
    // ras sheet
    ("このシートの前に置く（コード名か見出しの名前）", "Put it before this sheet (a code name or a tab name)"),
    ("このシートの後ろに置く（コード名か見出しの名前）", "Put it after this sheet (a code name or a tab name)"),
    ("シートの一覧（見出しの名前・コード名・ファイル・表示状態）を表示する", "List the sheets (tab name, code name, file, visibility)"),
    ("空のワークシートを追加し、objects/<コード名>.ras を作る", "Add an empty worksheet and create objects/<code name>.ras"),
    ("見出しの名前", "The tab name"),
    ("コード名（省略時は、空いている最初の Sheet<番号>）", "The code name (the first free Sheet<number> when omitted)"),
    ("ワークシートを複製し、そのファイルも複製する", "Copy a worksheet, and its file too"),
    ("複製するシート（コード名か見出しの名前）", "The sheet to copy (a code name or a tab name)"),
    ("複製先の見出しの名前（省略時は「<元の名前> (2)」）", "The tab name of the copy (\"<original name> (2)\" when omitted)"),
    ("複製先のコード名（省略時は、空いている最初の Sheet<番号>）", "The code name of the copy (the first free Sheet<number> when omitted)"),
    ("ワークシートと、そのファイルを削除する", "Remove a worksheet and its file"),
    ("削除するシート（コード名か見出しの名前）", "The sheet to remove (a code name or a tab name)"),
    ("ファイルにコードがある・ほかから参照されている場合も削除する", "Remove it even if its file has code or it is referred to elsewhere"),
    ("ワークシートの見出しの名前・コード名を変える（コード名を変えると、ファイル名とソースの参照も変える）", "Change the tab name or code name of a worksheet (a new code name also renames the file and updates the references in the sources)"),
    ("名前を変えるシート（コード名か見出しの名前）", "The sheet to rename (a code name or a tab name)"),
    ("新しい見出しの名前", "The new tab name"),
    ("新しいコード名", "The new code name"),
    // ras project
    ("プロジェクトの名前の変更（ras.toml・ブック・フォルダー）", "Rename a project (ras.toml, the workbook, the folder)"),
    ("プロジェクトの名前を変える（ras.toml の project.name、プロジェクトのフォルダーの中のブックのファイル名と project.workbook、プロジェクトのフォルダーの名前）", "Rename a project (project.name in ras.toml, the file name of the workbook in the project's folder and project.workbook, and the name of the project's folder)"),
    ("新しい名前", "The new name"),
    ("プロジェクトのフォルダーの名前は変えない", "Do not rename the project's folder"),
    ("ブックのファイル名は変えない", "Do not rename the workbook file"),
    ("何を変えるかを表示するだけで、変えない", "Only show what would change, without changing it"),
    // ras book
    ("ブックの全シートのセルを検索し、見つかったセルと内容を出力する（シートプレビューの検索と同じ。* は任意の文字列、? は 1 文字、~ は次の文字そのもの）。見つからなければ終了コード 1", "Find in the cells of every sheet of a workbook, and print the cells found with their contents (as the sheet preview's Find: * any characters, ? one character, ~ the next character as it is). Exit code 1 when nothing is found"),
    ("検索する文字列", "The text to find"),
    ("検索するシート（シート名・コード名・1 から始まる番号。複数指定できる。省略時は表示されているすべてのシート）", "The sheet to search (a sheet name, a code name, or a number from 1; can be repeated). Every visible sheet when omitted"),
    ("検索対象（formulas: 数式・入力した値、values: セルの表示、notes: メモ）", "Where to look (formulas: the formulas and typed values, values: what the cells show, notes: the notes)"),
    ("大文字と小文字を区別する", "Match case"),
    ("セルの内容全体が一致するものだけを検索する", "Match the entire cell contents only"),
    ("非表示のシートも検索する", "Search the hidden sheets too"),
    ("ブックの中身をテキストで出力する（シートの指定がなければ、シートの一覧・使用範囲・数式・名前・テーブル。ハイパーリンク・図形とコントロール・ウィンドウ枠の固定・シートの保護・外部リンクも）", "Print the contents of a workbook as text (without a sheet: the sheets, used ranges, formulas, names and tables; hyperlinks, shapes and controls, frozen panes, sheet protection and external links too)"),
    ("セルを出力するシート（シート名・コード名・1 から始まる番号。複数指定できる）", "The sheet whose cells to print (a sheet name, a code name, or a number from 1; can be repeated)"),
    ("出力する範囲（例: A1:F20、Sheet1!A1:F20）。省略時はシートの使用範囲", "The range to print (e.g. A1:F20, Sheet1!A1:F20). The used range of the sheet when omitted"),
    ("出力形式", "The output format"),
    ("表示形式とセルの表示（Text）も出力する", "Also print the number formats and the displayed text of the cells (Text)"),
    ("書式（フォント・塗りつぶし・罫線）が既定と違うセルを、同じ書式のセルをまとめて出力する（--sheet を指定したとき。csv 形式以外）", "Also print the cells whose format (font, fill, borders) differs from the default, cells of the same format together (with --sheet; not in the csv format)"),
    ("出力する行数の上限", "The maximum number of rows to print"),
    ("出力する列数の上限", "The maximum number of columns to print"),
    ("行数・列数の上限を付けずに出力する", "Print without the limits on rows and columns"),
    ("ブックを Excel のようなグリッドで表示する HTML を作る（値・数式・主な書式・結合セル・フィルター・図形・画像・グラフ・コントロール。--diff で変更されたセルを強調）", "Make an HTML page that shows the workbook as a grid like Excel (values, formulas, the main formatting, merged cells, filters, shapes, pictures, charts, controls; --diff highlights the changed cells)"),
    ("このブックからの変更を強調して表示する（例: 実行前のブック）", "Highlight the changes from this workbook (e.g. the workbook before a run)"),
    ("出力する HTML ファイル（省略時は build/view/<ブック名>.html）", "The HTML file to write (build/view/<workbook name>.html when omitted)"),
    ("HTML をファイルに書かず、標準出力に出す", "Write the HTML to the standard output instead of a file"),
    ("作った HTML を既定のブラウザーで開く", "Open the HTML page in the default browser"),
    ("行数・列数の上限（500 行 × 100 列）を付けずに表示する", "Show without the limits on rows and columns (500 rows × 100 columns)"),
    ("表示するブックの名前（省略時はファイル名）", "The name of the workbook to show (the file name when omitted)"),
    ("使われない（以前の版との互換のため受け付ける。図形・画像・コントロールは表示するブックのモデルから読む）", "Not used (accepted for compatibility with earlier versions: the shapes, pictures and controls are read from the model of the workbook shown)"),
    ("最初に表示するシート（コード名かシート名。両方に当たるときはコード名。例: Sheet1）", "The sheet to show first (a code name or a sheet name; the code name when both match; e.g. Sheet1)"),
    ("エディタのパネルで、セルの編集を受け付けるページにする（編集は `ras book edit` が行う）", "Make a page that accepts cell edits in the editor's panel (`ras book edit` makes the edits)"),
    ("--editable のページを実行モード（操作でプログラムのイベントを起こす）で開く", "Open the --editable page in run mode (actions raise the program's events)"),
    ("コントロールの状態（実行モードでプログラムが変えたもの。シート名ごとの JSON のファイル）", "The state of the controls (what the program changed in run mode; a JSON file keyed by sheet name)"),
    ("ブックのセルを Excel と同じように編集して、ファイルに書き込む（入力・クリア・コピーと移動・セルと行と列の挿入と削除）", "Edit the cells of a workbook as in Excel and write the file (enter, clear, copy and move, insert and delete cells, rows and columns)"),
    ("ブックのセルを Excel と同じように編集して、ファイルに書き込む（入力・クリア・コピーと移動・セルと行と列の挿入と削除）\n\n入力・クリア・挿入・削除はフラグ（--set / --clear / --insert / --delete）でも --op の JSON でも指定できる。ほかの編集（書式・列の幅と行の高さ・自動調整の fit・並べ替え・フィルター・図形など）は --op で指定する。フラグの編集が先、--op が後で、まとめて 1 回で書き込む。プロジェクトのブックのシートの追加・複製・削除・名前の変更は、objects/ のファイルも一緒に変える ras sheet で行う（--op の sheet はブックだけを変える。テスト用のブックなど、objects/ にファイルの無いブックに使う）", "Edit the cells of a workbook as in Excel and write the file (enter, clear, copy and move, insert and delete cells, rows and columns)\n\nEntering, clearing, inserting and deleting can be given by flags (--set / --clear / --insert / --delete) or as the JSON of --op. The other edits (formats, column widths and row heights, fitting them with fit, sorting, filters, shapes...) are given with --op. The edits of the flags come first, those of --op after, all written at once. Add, copy, remove and rename the sheets of the project's workbook with ras sheet, which changes the files of objects/ with them (the sheet edit of --op changes only the workbook: use it for workbooks without files in objects/, such as those of tests)"),
    ("編集するシート（コード名・シート名・1 から始まる番号）。編集がシートを指定していないときに使う", "The sheet to edit (a code name, a sheet name or a number from 1). Used by edits that do not name a sheet"),
    ("セルに入力する（例: --set B2=100、--set \"C2==B2*2\"、--set \"A1:A5=x\"）。複数指定できる", "Enter into cells (e.g. --set B2=100, --set \"C2==B2*2\", --set \"A1:A5=x\"). Can be repeated"),
    ("セルの数式と値をクリアする（例: --clear A1:C3）。複数指定できる", "Clear the formulas and values of cells (e.g. --clear A1:C3). Can be repeated"),
    ("行・列・セルを挿入する（例: --insert 3:4、--insert B:C、--insert B2:C3）。セルは --shift で動かす向きを指定する", "Insert rows, columns or cells (e.g. --insert 3:4, --insert B:C, --insert B2:C3). For cells, --shift gives the direction to shift"),
    ("行・列・セルを削除する（例: --delete 3:4、--delete B:C、--delete B2:C3）", "Delete rows, columns or cells (e.g. --delete 3:4, --delete B:C, --delete B2:C3)"),
    ("セルの挿入・削除で、ほかのセルを動かす向き（挿入: down / right、削除: up / left。既定は上下）", "The direction other cells shift when cells are inserted or deleted (insert: down / right, delete: up / left; vertical by default)"),
    ("編集を JSON で指定する（1 つの編集か、その配列。例: '{\"op\":\"copy\",\"from\":\"A1:B2\",\"to\":\"D1\"}'、'{\"op\":\"fit\",\"range\":\"A:C\"}'）。複数指定できる", "Edits as JSON (one edit or an array of them; e.g. '{\"op\":\"copy\",\"from\":\"A1:B2\",\"to\":\"D1\"}', '{\"op\":\"fit\",\"range\":\"A:C\"}'). Can be repeated"),
    ("編集の JSON を読むファイル（`-` で標準入力）", "A file to read the JSON of the edits from (`-` for the standard input)"),
    ("書き換えたブックを別のファイルに書く（元のブックは変えない）", "Write the edited workbook to another file (the original is not changed)"),
    ("書き換えた後のブックのグリッド（`ras book view --stdout` と同じ HTML）を標準出力に出す", "Write the grid of the edited workbook (the HTML of `ras book view --stdout`) to the standard output"),
    ("--view の HTML を、セルの編集を受け付けるページにする", "Make the HTML of --view a page that accepts cell edits"),
    ("--view の HTML で、行数・列数の上限を付けずに表示する", "Show the HTML of --view without the limits on rows and columns"),
    ("数式の部分（標準入力の JSON の数式の配列）を、セルにあるものとして計算して JSON で出力する（エディターのシートプレビューの数式バーのデバッグ用）", "Work out the parts of a formula (a JSON array of formulas on the standard input) as if they were in the cell, and print their values as JSON (for the debugging of the formula bar of the editor's sheet preview)"),
    ("数式のあるブック", "The workbook of the formula"),
    ("数式のあるシートの名前", "The name of the sheet of the formula"),
    ("数式のあるセル（例: C1）", "The cell of the formula (e.g. C1)"),
    ("記録した編集（*.edits.jsonl。RAS on web の「編集の記録」）を、ブックに記録の順に行い直す（元に戻す・やり直しも。マクロが変えたところでは、記録したブックに替え、マクロが変えたものを出力する）。--check で、各手順の後のブックが、その編集をファイルに行ったブックと同じかを確かめる", "Play the recorded edits (*.edits.jsonl, RAS on web's edit recording) again on a workbook in their order (undo and redo too; where the macros changed it, the workbook recorded takes its place, and what they changed is printed). With --check, make sure that after each step the workbook is the one those edits made on the file give"),
    ("編集の記録（1 行に 1 手順の JSON Lines。{\"edit\": 編集}・{\"undo\": true}・{\"redo\": true}・マクロが変えたブックの {\"book\": ...}）", "The recording of the edits (JSON Lines, a step a line: {\"edit\": edits}, {\"undo\": true}, {\"redo\": true}, the workbook as the macros changed it: {\"book\": ...})"),
    ("対象ブック（省略時は記録の workbook を記録のフォルダーから探し、なければ ras.toml の project.workbook）", "The workbook (when omitted, the workbook the recording names, in its folder; else project.workbook of ras.toml)"),
    ("行い直した後のブックを書くファイル（省略時は build/replay/ にブックの名前で。--check だけのときは書かない）", "The file to write the workbook to after the steps (build/replay/<workbook name> when omitted; nothing is written with --check alone)"),
    ("各手順の後のブックを、その時点の編集をファイルに順に行ったブックと比べ、違いを出力する（違いがあれば終了コード 1）", "Compare the workbook after each step with the one the edits so far made on the file in turn give, and print what differs (exit code 1 when anything does)"),
    ("2 つのブックのセル（値・数式・表示形式。--styles で書式も）と構造（シート、行・列の挿入と削除の推定）、ハイパーリンク・図形とコントロール・表示・シートの保護・外部リンクの差分を出力する", "Print the differences between two workbooks: their cells (values, formulas, number formats; with --styles, formats too), structure (sheets, likely inserted and deleted rows and columns), hyperlinks, shapes and controls, views, sheet protection and external links"),
    ("text 形式で出力するセルの数の上限", "The maximum number of cells printed in the text format"),
    ("--diff の差分を、グリッドではなく行ごと（GitHub の差分のような表示）で開く", "Open the differences of --diff row by row (as GitHub shows a diff) instead of as the grid"),
    ("text・markdown 形式で出力するセルの数の上限", "The maximum number of cells written in the text and markdown formats"),
    ("出力形式（csv: 1 行に 1 件の変更、markdown: シートごとの表、html: AFTER のグリッドに変更を強調したページ。ras book view --diff と同じ）", "The output format (csv: a change on each line; markdown: a table for each sheet; html: the grid of AFTER with the changes marked, as ras book view --diff makes it)"),
    ("書き出すファイル（省略時は標準出力。拡張子が .csv / .json / .md / .html で --format が無ければ、その形式。csv のファイルは Excel で開けるように BOM 付き）", "The file to write (the standard output when omitted). Without --format, its extension (.csv / .json / .md / .html) gives the format. A CSV file has a BOM, for Excel to open it"),
    ("行数・列数の上限を付けずに出力する（text・markdown ではセルの数、html では 500 行 × 100 列の表示）", "Write everything, without the limits (the number of cells for text and markdown; the 500 rows × 100 columns shown for html)"),
    ("セルの書式（フォント・塗りつぶし・罫線）の違いも出力する", "Also print the differences in the formats of the cells (font, fill, borders)"),
];

#[cfg(test)]
mod tests {
    use super::*;
    use clap::CommandFactory;

    fn texts(cmd: &Command, out: &mut Vec<String>) {
        let mut push = |s: Option<&StyledStr>| {
            if let Some(s) = s {
                out.push(s.to_string());
            }
        };
        push(cmd.get_about());
        push(cmd.get_long_about());
        for arg in cmd.get_arguments() {
            push(arg.get_help());
            push(arg.get_long_help());
        }
        for sub in cmd.get_subcommands() {
            texts(sub, out);
        }
    }

    fn japanese(s: &str) -> bool {
        s.chars().any(|c| {
            matches!(c, '\u{3040}'..='\u{30ff}' | '\u{3400}'..='\u{9fff}' | '\u{ff00}'..='\u{ffef}')
        })
    }

    /// Every help text of the command tree has its English: a new option without one fails here.
    #[test]
    fn every_help_text_is_translated() {
        let mut all = Vec::new();
        texts(&crate::Cli::command(), &mut all);
        let missing: Vec<&String> = all
            .iter()
            .filter(|s| japanese(s) && !EN.iter().any(|(ja, _)| ja == s))
            .collect();
        assert!(
            missing.is_empty(),
            "no English in help_en::EN for:\n{}",
            missing
                .iter()
                .map(|s| format!("{s:?}"))
                .collect::<Vec<_>>()
                .join("\n")
        );
        for (ja, en) in EN {
            assert!(!japanese(en), "the English of {ja:?} has Japanese");
        }
    }

    #[test]
    fn translation_reaches_every_text() {
        let mut all = Vec::new();
        texts(&translate(crate::Cli::command()), &mut all);
        let left: Vec<&String> = all.iter().filter(|s| japanese(s)).collect();
        assert!(left.is_empty(), "left in Japanese: {left:?}");
    }
}
