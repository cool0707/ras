//! Working without Excel from the command line: `ras book dump` / `diff`, `ras run` and
//! `ras test` (the roadmap's P0). `ras run` and `ras test` need `node` on PATH and are skipped
//! without it; the `ras_book` addon is built with Cargo for the test run.

use std::path::{Path, PathBuf};
use std::process::Command;
use std::sync::OnceLock;

use ras_workbook::book::{Book, Val};
use ras_workbook::RangeRef;

fn has_node() -> bool {
    let found = Command::new("node")
        .arg("--version")
        .output()
        .is_ok_and(|o| o.status.success());
    if !found {
        eprintln!("skipped: node is not installed");
    }
    found
}

/// The `ras_book` addon as Node loads it. `cargo test` does not build the library of another
/// package for an integration test, so it is built here, into the same target directory.
fn addon() -> &'static Path {
    static BUILT: OnceLock<PathBuf> = OnceLock::new();
    BUILT.get_or_init(|| {
        let exe = PathBuf::from(env!("CARGO_BIN_EXE_ras"));
        let profile_dir = exe.parent().expect("the binary is in <target>/<profile>");
        let target_dir = profile_dir
            .parent()
            .expect("the profile directory is in the target directory");
        let mut cmd = Command::new(env!("CARGO"));
        cmd.args(["build", "-p", "ras-book", "--target-dir"])
            .arg(target_dir)
            .current_dir(env!("CARGO_MANIFEST_DIR"));
        if profile_dir.file_name().is_some_and(|n| n == "release") {
            cmd.arg("--release");
        }
        let out = cmd.output().expect("cargo");
        assert!(
            out.status.success(),
            "cargo build -p ras-book failed:\n{}",
            String::from_utf8_lossy(&out.stderr)
        );
        let name = if cfg!(windows) {
            "ras_book.dll"
        } else if cfg!(target_os = "macos") {
            "libras_book.dylib"
        } else {
            "libras_book.so"
        };
        let node =
            std::env::temp_dir().join(format!("ras-offline-test-{}.node", std::process::id()));
        std::fs::copy(profile_dir.join(name), &node).expect("the addon was built");
        node
    })
}

/// Runs `ras`; returns the exit code, stdout and stderr.
fn ras(dir: &Path, args: &[&str]) -> (i32, String, String) {
    let mut cmd = Command::new(env!("CARGO_BIN_EXE_ras"));
    // The messages the tests compare are the Japanese ones.
    cmd.args(args)
        .current_dir(dir)
        .env_remove("RAS_NODE")
        .env("RAS_LANG", "ja");
    if args.first().is_some_and(|a| *a == "run" || *a == "test") {
        cmd.env("RAS_BOOK_ADDON", addon());
    }
    let out = cmd.output().expect("run ras");
    (
        out.status.code().unwrap_or(-1),
        String::from_utf8_lossy(&out.stdout).into_owned(),
        String::from_utf8_lossy(&out.stderr).into_owned(),
    )
}

fn temp_dir(name: &str) -> PathBuf {
    let dir = std::env::temp_dir().join(format!("ras-offline-test-{name}-{}", std::process::id()));
    let _ = std::fs::remove_dir_all(&dir);
    std::fs::create_dir_all(&dir).unwrap();
    dir
}

fn at(a1: &str) -> RangeRef {
    RangeRef::parse(a1).unwrap()
}

fn text(s: &str) -> Val {
    Val::Text(s.into())
}

/// A workbook with a header, three rows of data and a formula in each.
fn sales() -> Book {
    let mut b = Book::new_book();
    b.set_values(
        0,
        at("A1:C1"),
        &[vec![text("商品"), text("数量"), text("金額")]],
    )
    .unwrap();
    b.set_values(
        0,
        at("A2:B4"),
        &[
            vec![text("りんご"), Val::Num(3.0)],
            vec![text("みかん"), Val::Num(5.0)],
            vec![text("ぶどう"), Val::Num(2.0)],
        ],
    )
    .unwrap();
    b.set_formulas(0, at("C2:C4"), &[vec![text("=B2*100")]], false)
        .unwrap();
    b.set_formulas(0, at("C5"), &[vec![text("=SUM(C2:C4)")]], false)
        .unwrap();
    b.add_name("合計", None, "Sheet1!$C$5").unwrap();
    b
}

/// A project with one workbook `Book.xlsx` and the given files.
fn project(name: &str, book: &mut Book, files: &[(&str, &str)]) -> PathBuf {
    let dir = temp_dir(name);
    std::fs::write(
        dir.join("ras.toml"),
        "[project]\nname = \"Sales\"\nworkbook = \"Book.xlsx\"\n",
    )
    .unwrap();
    book.save(&dir.join("Book.xlsx")).unwrap();
    for (path, text) in files {
        let p = dir.join(path);
        std::fs::create_dir_all(p.parent().unwrap()).unwrap();
        std::fs::write(p, text).unwrap();
    }
    dir
}

const REPORT: &str = r#"export function rebuildReport() {
    const ws = Sheet1;
    const last = ws.lastRow();
    for (let r = 2; r <= last; r++) {
        ws.cells(r, 4).value = ws.cells(r, 2).value * 2;
    }
    debug.print("rows", last - 1);
}

export function lastRow(this: Excel.Worksheet, col: int = 1): int {
    return this.cells(this.rows.count, col).end(xlUp).row;
}

export function ask(): string {
    if (msgBox("続けますか", vbYesNo) != vbYes) {
        return "";
    }
    const month = inputBox("月", "入力", "2026/1");
    Sheet1.range("F1").value = "'" + month;
    return month;
}

export function askAndPrint() {
    debug.print("answer", ask());
}

export function outOfRange() {
    const a: int[] = [1, 2];
    Sheet1.range("F2").value = "before";
    debug.print(a[5]);
}
"#;

/// `objects/Sheet1.ras`: the module of the sheet.
const SHEET1: &str = r#"@on("Worksheet.Change")
function changed(target: Excel.Range) {
    if (target.address == "$H$1") {
        throw new Error("H1 は書き換えられません");
    }
}
"#;

#[test]
fn book_dump_writes_the_outline_and_the_cells() {
    let dir = temp_dir("dump");
    sales().save(&dir.join("Book.xlsx")).unwrap();

    let (code, out, err) = ras(&dir, &["book", "dump", "Book.xlsx"]);
    assert_eq!(code, 0, "{err}");
    assert!(
        out.contains(
            "1. Sheet1（コード名 Sheet1）  使用範囲 A1:C5、値のあるセル 13 個（うち数式 4 個）"
        ),
        "{out}"
    );
    // Formulas filled down are written once.
    assert!(
        out.contains("数式: C2:C4 =B2*100（同じ形の数式 3 個）"),
        "{out}"
    );
    assert!(out.contains("数式: C5 =SUM(C2:C4)"), "{out}");
    assert!(out.contains("合計 = Sheet1!$C$5"), "{out}");

    let (code, out, err) = ras(
        &dir,
        &[
            "book",
            "dump",
            "Book.xlsx",
            "--sheet",
            "Sheet1",
            "--range",
            "A1:C2",
        ],
    );
    assert_eq!(code, 0, "{err}");
    assert!(out.contains("A1\t\"商品\"\n"), "{out}");
    assert!(out.contains("B2\t3\n"), "{out}");
    assert!(out.contains("C2\t=B2*100\t→ 300\n"), "{out}");
    assert!(!out.contains("A3"), "{out}");

    // A sheet by its number, as CSV and as Markdown.
    let (_, out, _) = ras(
        &dir,
        &[
            "book",
            "dump",
            "Book.xlsx",
            "--sheet",
            "1",
            "--range",
            "A1:C2",
            "--format",
            "csv",
        ],
    );
    assert_eq!(out, "商品,数量,金額\nりんご,3,300\n");
    let (_, out, _) = ras(
        &dir,
        &[
            "book",
            "dump",
            "Book.xlsx",
            "--range",
            "Sheet1!A1:B2",
            "--format",
            "markdown",
        ],
    );
    assert!(
        out.contains("| | A | B |\n|---|---|---|\n| 1 | 商品 | 数量 |\n| 2 | りんご | 3 |\n"),
        "{out}"
    );

    let (_, out, _) = ras(
        &dir,
        &[
            "book",
            "dump",
            "Book.xlsx",
            "--sheet",
            "Sheet1",
            "--format",
            "json",
            "--formats",
        ],
    );
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(v["usedRange"], "A1:C5");
    let c2 = v["cells"]
        .as_array()
        .unwrap()
        .iter()
        .find(|c| c["address"] == "C2")
        .unwrap();
    assert_eq!(
        (
            c2["formula"].as_str(),
            c2["value"].as_f64(),
            c2["type"].as_str(),
            c2["text"].as_str()
        ),
        (Some("=B2*100"), Some(300.0), Some("number"), Some("300"))
    );

    // More than the limit: what was written is told, with how to see the rest.
    let (_, out, _) = ras(
        &dir,
        &[
            "book",
            "dump",
            "Book.xlsx",
            "--sheet",
            "Sheet1",
            "--max-rows",
            "2",
        ],
    );
    assert!(
        out.contains("5 行 × 3 列のうち A1:C2 を出力しました"),
        "{out}"
    );
    assert!(!out.contains("A3\t"), "{out}");

    let (code, _, err) = ras(&dir, &["book", "dump", "Book.xlsx", "--sheet", "なし"]);
    assert_eq!(code, 2);
    assert!(
        err.contains("シート `なし` が見つかりません（シート: Sheet1）"),
        "{err}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn book_diff_tells_cells_and_structure() {
    let dir = temp_dir("diff");
    sales().save(&dir.join("a.xlsx")).unwrap();

    let (code, out, _) = ras(&dir, &["book", "diff", "a.xlsx", "a.xlsx"]);
    assert_eq!((code, out.as_str()), (0, "差分はありません\n"));

    // A value, a formula, a number format, a new sheet and a name.
    let mut b = sales();
    b.set_values(0, at("B3"), &[vec![Val::Num(7.0)]]).unwrap();
    b.set_formulas(0, at("C4"), &[vec![text("=B4*200")]], false)
        .unwrap();
    b.set_number_format(0, at("B2"), "0.00").unwrap();
    let added = b.add_sheet(1, Some("集計")).unwrap();
    b.set_values(added, at("A1"), &[vec![text("計")]]).unwrap();
    b.add_name("税率", None, "0.1").unwrap();
    b.save(&dir.join("b.xlsx")).unwrap();
    let (code, out, err) = ras(&dir, &["book", "diff", "a.xlsx", "b.xlsx"]);
    assert_eq!(code, 1, "{err}");
    assert!(out.contains("+ シート「集計」を追加"), "{out}");
    assert!(
        out.contains("  B2\t3 → 3\t表示形式 General → 0.00"),
        "{out}"
    );
    assert!(out.contains("  B3\t5 → 7"), "{out}");
    assert!(
        out.contains("  C3\t=B3*100（500） → =B3*100（700）"),
        "{out}"
    );
    assert!(
        out.contains("  C4\t=B4*100（200） → =B4*200（400）"),
        "{out}"
    );
    assert!(out.contains("集計:\n  A1\t（空） → \"計\""), "{out}");
    assert!(out.contains("+ 名前 税率 =0.1"), "{out}");
    let (_, out, _) = ras(
        &dir,
        &["book", "diff", "a.xlsx", "b.xlsx", "--format", "json"],
    );
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(
        v["structure"][0],
        serde_json::json!({ "kind": "sheetAdded", "sheet": "集計" })
    );
    let b3 = v["cells"]
        .as_array()
        .unwrap()
        .iter()
        .find(|c| c["address"] == "B3")
        .unwrap();
    assert_eq!(
        (
            b3["before"]["value"].as_str(),
            b3["after"]["value"].as_str()
        ),
        (Some("5"), Some("7"))
    );

    // A row inserted: told as that, not as every cell below it changed.
    let mut c = Book::new_book();
    c.set_values(
        0,
        at("A1:C1"),
        &[vec![text("商品"), text("数量"), text("金額")]],
    )
    .unwrap();
    c.set_values(
        0,
        at("A2:B5"),
        &[
            vec![text("りんご"), Val::Num(3.0)],
            vec![text("もも"), Val::Num(1.0)],
            vec![text("みかん"), Val::Num(5.0)],
            vec![text("ぶどう"), Val::Num(2.0)],
        ],
    )
    .unwrap();
    c.set_formulas(0, at("C2:C5"), &[vec![text("=B2*100")]], false)
        .unwrap();
    c.set_formulas(0, at("C6"), &[vec![text("=SUM(C2:C5)")]], false)
        .unwrap();
    c.add_name("合計", None, "Sheet1!$C$6").unwrap();
    c.save(&dir.join("c.xlsx")).unwrap();
    let (code, out, _) = ras(&dir, &["book", "diff", "a.xlsx", "c.xlsx"]);
    assert_eq!(code, 1);
    assert!(out.contains("~ Sheet1: 行 3 を挿入（推定）"), "{out}");
    assert!(!out.contains("  A4\t"), "the rows below only moved: {out}");
    assert!(
        out.contains("~ 名前 合計 =Sheet1!$C$5 → =Sheet1!$C$6"),
        "{out}"
    );

    // A sheet with the same cells under another name was renamed.
    let mut d = sales();
    d.rename_sheet(0, "売上").unwrap();
    d.save(&dir.join("d.xlsx")).unwrap();
    let (_, out, _) = ras(&dir, &["book", "diff", "a.xlsx", "d.xlsx"]);
    assert!(
        out.contains("~ シート「Sheet1」の名前を「売上」に変更"),
        "{out}"
    );
    assert!(!out.contains("  A1\t"), "{out}");
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn book_dump_and_diff_tell_formats_with_styles() {
    let dir = temp_dir("styles");
    let mut a = sales();
    // The header: bold on yellow, with a border below.
    a.set_format(0, at("A1:C1"), "font.bold", &Val::Bool(true))
        .unwrap();
    a.set_format(0, at("A1:C1"), "interior.color", &Val::Num(65535.0))
        .unwrap();
    a.set_format(0, at("A1:C1"), "borders.9.linestyle", &Val::Num(1.0))
        .unwrap();
    a.save(&dir.join("a.xlsx")).unwrap();

    let (code, out, err) = ras(
        &dir,
        &["book", "dump", "a.xlsx", "--sheet", "Sheet1", "--styles"],
    );
    assert_eq!(code, 0, "{err}");
    assert!(out.contains("書式（既定のフォント "), "{out}");
    assert!(
        out.contains("  A1:C1\tbold, fill #FFFF00, border-bottom thin\n"),
        "{out}"
    );
    // Without --styles, the output is as it was.
    let (_, out, _) = ras(&dir, &["book", "dump", "a.xlsx", "--sheet", "Sheet1"]);
    assert!(!out.contains("書式"), "{out}");
    let (code, _, err) = ras(
        &dir,
        &[
            "book", "dump", "a.xlsx", "--sheet", "Sheet1", "--styles", "--format", "csv",
        ],
    );
    assert_eq!(code, 2);
    assert!(err.contains("--styles は csv 形式では使えません"), "{err}");

    // The header's fill changed, and a total got red.
    let mut b = Book::open(&dir.join("a.xlsx")).unwrap();
    b.set_format(0, at("A1:C1"), "interior.color", &Val::Num(15773696.0))
        .unwrap();
    b.set_format(0, at("C5"), "font.color", &Val::Num(255.0))
        .unwrap();
    b.save(&dir.join("b.xlsx")).unwrap();
    let (code, out, _) = ras(&dir, &["book", "diff", "a.xlsx", "b.xlsx"]);
    assert_eq!((code, out.as_str()), (0, "差分はありません\n"));
    let (code, out, err) = ras(&dir, &["book", "diff", "a.xlsx", "b.xlsx", "--styles"]);
    assert_eq!(code, 1, "{err}");
    assert!(
        out.contains("  A1\t\"商品\"\t書式 fill #FFFF00 → #00B0F0\n"),
        "{out}"
    );
    assert!(
        out.contains("  C5\t=SUM(C2:C4)（1000）\t書式 color なし → #FF0000\n"),
        "{out}"
    );
    assert!(out.contains("差分 4 件（構造 0、セル 4、名前 0）"), "{out}");
    let (_, out, _) = ras(
        &dir,
        &[
            "book", "diff", "a.xlsx", "b.xlsx", "--styles", "--format", "json",
        ],
    );
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    let c5 = v["cells"]
        .as_array()
        .unwrap()
        .iter()
        .find(|c| c["address"] == "C5")
        .unwrap();
    assert_eq!(c5["after"]["style"]["color"], "#FF0000");
    assert!(c5["before"].get("style").is_none(), "{c5}");
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn run_reports_output_dialogs_errors_and_changed_cells() {
    if !has_node() {
        return;
    }
    let dir = project(
        "run",
        &mut sales(),
        &[("src/report.ras", REPORT), ("objects/Sheet1.ras", SHEET1)],
    );

    let (code, out, err) = ras(&dir, &["run", "--list"]);
    assert_eq!(code, 0, "{err}");
    assert_eq!(
        out, "Report.rebuildReport\nReport.askAndPrint\nReport.outOfRange\nReport.ask\n",
        "{out}"
    );

    let (code, out, err) = ras(&dir, &["run", "Report.rebuildReport"]);
    assert_eq!(code, 0, "{out}{err}");
    assert!(out.contains("rows 3\n"), "{out}");
    assert!(
        out.contains("変更されたセル（Book.xlsx → build/debug/workbooks/Book.xlsx）:"),
        "{out}"
    );
    assert!(out.contains("  D2\t（空） → 6"), "{out}");
    assert!(out.contains("  D4\t（空） → 4"), "{out}");
    // The project's workbook is not written.
    let (code, _, _) = ras(
        &dir,
        &[
            "book",
            "diff",
            "Book.xlsx",
            "build/debug/workbooks/Book.xlsx",
        ],
    );
    assert_eq!(code, 1);
    assert!(Book::open(&dir.join("Book.xlsx"))
        .unwrap()
        .cells(0, at("D1:D9"))
        .unwrap()
        .is_empty());

    // The answers of the dialogs come from the command line, in order.
    let (code, out, err) = ras(
        &dir,
        &[
            "run",
            "askAndPrint",
            "--msgbox",
            "vbYes",
            "--inputbox",
            "2026/4",
        ],
    );
    assert_eq!(code, 0, "{out}{err}");
    assert!(out.contains("[MsgBox] 続けますか → vbYes\n"), "{out}");
    assert!(out.contains("answer 2026/4\n"), "{out}");
    assert!(out.contains("  F1\t（空） → \"2026/4\""), "{out}");

    // Without them, the defaults (and that is told).
    let (code, out, _) = ras(&dir, &["run", "askAndPrint", "--json"]);
    assert_eq!(code, 0, "{out}");
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(v["ok"], true);
    assert_eq!(v["printed"], serde_json::json!(["answer "]));
    assert_eq!(v["dialogs"][0]["kind"], "msgBox");
    assert_eq!(
        (
            v["dialogs"][0]["answer"].as_i64(),
            v["dialogs"][0]["answered"].as_bool()
        ),
        (Some(1), Some(false))
    );
    assert_eq!(v["workbooks"], serde_json::json!([]));

    // A run-time error: its number, description and place; what was written before it.
    let (code, out, err) = ras(&dir, &["run", "outOfRange"]);
    assert_eq!(code, 1, "{out}{err}");
    assert!(
        err.contains("実行時エラー 9: インデックスが有効範囲にありません。"),
        "{err}"
    );
    assert!(err.contains("（src/report.ras:30）"), "{err}");
    assert!(out.contains("  F2\t（空） → \"before\""), "{out}");
    let (code, out, _) = ras(&dir, &["run", "outOfRange", "--json"]);
    assert_eq!(code, 1);
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(
        (
            v["ok"].as_bool(),
            v["error"]["code"].as_i64(),
            v["error"]["file"].as_str(),
            v["error"]["line"].as_i64()
        ),
        (Some(false), Some(9), Some("src/report.ras"), Some(30))
    );
    assert_eq!(v["workbooks"][0]["diff"]["cells"][0]["address"], "F2");

    let (code, _, err) = ras(&dir, &["run", "nothing"]);
    assert_eq!(code, 1, "{err}");
    assert!(
        err.contains("実行する関数 `nothing` が見つかりません"),
        "{err}"
    );
    let (code, _, err) = ras(&dir, &["run"]);
    assert_eq!(code, 2);
    assert!(
        err.contains("実行する関数を指定してください（候補: Report.rebuildReport"),
        "{err}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

const REPORT_TEST: &str = r#"import { rebuildReport, lastRow, ask } from "../src/report";
import { twice } from "./helper";

let runs = 0;

describe("lastRow", () => {
    test("データの最終行を返す", () => {
        expect(Sheet1.lastRow()).toBe(4);
    });

    test.each([[1, 4], [3, 5], [9, 1]])("列 %i の最終行は %i", (col: int, want: int) => {
        expect(Sheet1.lastRow(col)).toBe(want);
    });
});

describe("rebuildReport", () => {
    let last: int;

    beforeAll(() => {
        Sheet1.range("G1").value = "prepared";
        last = Sheet1.lastRow();
    });

    test("D 列に数量の 2 倍を書く", () => {
        rebuildReport();
        runs++;
        expect(Sheet1.cells(2, 4).value).toBe(6);
        expect(Sheet1.cells(last, 4).value).toBe(twice(2));
        expect(Sheet1.range("D2:D4").value).toEqual([[6], [10], [4]]);
        expect(printed()).toEqual(["rows 3"]);
    });

    test("前のテストの変更は残らず、beforeAll の準備は残る", () => {
        expect(Sheet1.cells(2, 4).value).toBeEmpty();
        expect(Sheet1.range("G1").value).toBe("prepared");
        // Module variables stay, as the variables of the file do.
        expect(runs).toBe(1);
    });

    test("失敗するテスト", () => {
        rebuildReport();
        expect(Sheet1.cells(2, 4).value).toBe(7);
    });

    test.skip("あとで直す", () => {
        expect(1).toBe(2);
    });
    test.todo("空のシート");
});

describe("ダイアログ", () => {
    test("置き換えた応答を返す", () => {
        const box = mockMsgBox((prompt, buttons) => vbYes);
        const input = mockInputBox(() => "2026/5");
        expect(ask()).toBe("2026/5");
        expect(box.calls.length).toBe(1);
        expect(box.calls[0].prompt).toContain("続けます");
        expect(input.calls[0].defaultValue).toBe("2026/1");
        expect(Sheet1.range("F1").value).toBe("2026/5");
    });

    test("置き換えは次のテストに残らない", () => {
        expect(ask()).toBe("");
    });
});
"#;

const MORE_TEST: &str = r#"struct Point { x: int; y: int; }

function origin(): Point {
    return { x: 0, y: 0 };
}

describe("マッチャ", () => {
    test("値", () => {
        expect(1 + 1).toBe(2);
        expect(1 + 1).not.toBe(3);
        expect(0.1 + 0.2).toBeCloseTo(0.3);
        expect(3).toBeGreaterThan(2);
        expect(3).toBeLessThanOrEqual(3);
        expect("abc").toContain("b");
        expect([1, 2, 3]).toContain(2);
        expect([1, 2, 3]).toHaveLength(3);
        expect("abc-123").toMatch("^[a-z]+-\\d+$");
        expect(origin()).toEqual({ x: 0, y: 0 });
        expect(origin()).not.toEqual({ x: 0, y: 1 });
        expect(Sheet1.range("Z99").value).toBeEmpty();
        expect(1).toBeTruthy();
        expect(0).toBeFalsy();
    });

    test("エラー", () => {
        const a: int[] = [1];
        expect(() => a[3]).toThrow();
        expect(() => a[3]).toThrow(9);
        expect(() => a[0]).not.toThrow();
        expect(() => { throw new Error("だめです"); }).toThrow("だめ");
    });

    test("try の中で失敗したマッチャも失敗になる", () => {
        try {
            expect(1).toBe(2);
        } catch (e) {
            debug.print("caught");
        }
    });
});

describe("置き換え", () => {
    test("手書き VBA と COM オブジェクト", () => {
        const run = mockRun("Legacy", (a: int, b: int) => a + b);
        expect(application.run("Legacy", 2, 3)).toBe(5);
        expect(run.calls.length).toBe(1);
        const made = mockCreateObject("ADODB.Connection", () => new Scripting.Dictionary());
        const conn = createObject("ADODB.Connection");
        expect(made.calls.length).toBe(1);
        expect(conn == null).toBeFalsy();
    });

    test("置き換えていない手書き VBA はエラー", () => {
        expect(() => application.run("Legacy")).toThrow(445);
    });
});

describe("ブックとファイル", () => {
    test("useWorkbook はブックの中身を置き換える", () => {
        const wb = useWorkbook("test/fixtures/other.xlsx");
        expect(wb.name).toBe("Book.xlsx");
        expect(Sheet1.range("A1").value).toBe("fixture");
        expect(Sheet1.name).toBe("データ");
    });

    test("次のテストでは元に戻る", () => {
        expect(Sheet1.range("A1").value).toBe("商品");
        expect(workbooks.count).toBe(1);
    });

    test("tempDir は空のフォルダー", () => {
        const fso = new Scripting.FileSystemObject();
        const dir = tempDir();
        expect(fso.folderExists(dir)).toBeTruthy();
        fso.createTextFile(fso.buildPath(dir, "a.txt")).close();
        expect(fso.getFolder(dir).files.count).toBe(1);
    });

    test("イベント ハンドラのエラーはテストを失敗にする", () => {
        Sheet1.range("H1").value = 1;
    });
});

describe("フック", () => {
    let order = "";
    beforeEach(() => { order = order + "a"; });
    afterEach(() => { order = order + "z"; });

    describe("内側", () => {
        beforeEach(() => { order = order + "b"; });
        afterEach(() => { order = order + "y"; });
        test("外側から順に実行する", () => {
            expect(order).toBe("ab");
        });
        test("afterEach は内側から順に実行する", () => {
            expect(order).toBe("abyzab");
        });
    });

    describe("beforeAll の失敗", () => {
        beforeAll(() => {
            throw new Error("準備できません");
        });
        test("実行されない", () => {
            debug.print("not reached");
        });
    });
});
"#;

/// The results of a run with `--reporter json`, by full name.
fn results(out: &str) -> Vec<serde_json::Value> {
    out.lines()
        .filter_map(|l| serde_json::from_str::<serde_json::Value>(l).ok())
        .collect()
}

fn result<'a>(events: &'a [serde_json::Value], name: &str) -> &'a serde_json::Value {
    events
        .iter()
        .find(|e| {
            e["type"] == "test"
                && e["name"].as_array().is_some_and(|n| {
                    n.iter()
                        .filter_map(|x| x.as_str())
                        .collect::<Vec<_>>()
                        .join(" > ")
                        == name
                })
        })
        .unwrap_or_else(|| panic!("no result for `{name}` in {events:#?}"))
}

fn test_project(name: &str) -> PathBuf {
    let dir = project(
        name,
        &mut sales(),
        &[
            ("src/report.ras", REPORT),
            ("objects/Sheet1.ras", SHEET1),
            (
                "test/helper.ras",
                "export function twice(n: int): int {\n    return n * 2;\n}\n",
            ),
            ("test/report.test.ras", REPORT_TEST),
            ("test/more.test.ras", MORE_TEST),
        ],
    );
    let mut other = Book::new_book();
    other.rename_sheet(0, "データ").unwrap();
    other
        .set_values(0, at("A1"), &[vec![text("fixture")]])
        .unwrap();
    std::fs::create_dir_all(dir.join("test/fixtures")).unwrap();
    other.save(&dir.join("test/fixtures/other.xlsx")).unwrap();
    dir
}

#[test]
fn test_lists_runs_and_reports() {
    if !has_node() {
        return;
    }
    let dir = test_project("test");

    // The list comes from the syntax: nothing runs.
    let (code, out, err) = ras(&dir, &["test", "--list", "test/report.test.ras"]);
    assert_eq!(code, 0, "{err}");
    assert!(out.starts_with("test/report.test.ras\n  lastRow\n    データの最終行を返す\n    列 1 の最終行は 4\n    列 3 の最終行は 5\n    列 9 の最終行は 1\n  rebuildReport\n"), "{out}");
    assert!(
        out.contains("    あとで直す（skip）\n    空のシート（todo）\n"),
        "{out}"
    );
    let (_, out, _) = ras(&dir, &["test", "--list", "--reporter", "json"]);
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(v["files"][0]["file"], "test/more.test.ras");
    assert_eq!(
        v["files"][1]["tests"][0],
        serde_json::json!({ "type": "describe", "name": "lastRow", "line": 6, "column": 1, "children": [
        { "type": "test", "name": "データの最終行を返す", "line": 7, "column": 5 },
        { "type": "test", "name": "列 1 の最終行は 4", "line": 11, "column": 5 },
        { "type": "test", "name": "列 3 の最終行は 5", "line": 11, "column": 5 },
        { "type": "test", "name": "列 9 の最終行は 1", "line": 11, "column": 5 },
    ] })
    );

    let (code, out, err) = ras(&dir, &["test", "test/report.test.ras"]);
    assert_eq!(code, 1, "{out}{err}");
    assert!(out.contains("  ✓ lastRow > データの最終行を返す"), "{out}");
    assert!(out.contains("  ✓ lastRow > 列 3 の最終行は 5"), "{out}");
    assert!(
        out.contains("  ✓ rebuildReport > 前のテストの変更は残らず、beforeAll の準備は残る"),
        "{out}"
    );
    assert!(out.contains("  ✗ rebuildReport > 失敗するテスト"), "{out}");
    assert!(out.contains("      toBe: 期待値 7、実際の値 6\n      at test/report.test.ras:42:9\n      debug.print:\n        rows 3\n      ブック: build/test/workbooks/report.test/rebuildReport _ 失敗するテスト.xlsx"), "{out}");
    // What the failed test changed, from the workbook as it was when the test started.
    assert!(
        out.contains("      テストの初めからの変更:\n        Sheet1:\n          D2\t（空） → 6\n"),
        "{out}"
    );
    assert!(
        out.contains("  - rebuildReport > あとで直す（スキップ）"),
        "{out}"
    );
    assert!(
        out.contains("  □ rebuildReport > 空のシート（未実装）"),
        "{out}"
    );
    assert!(
        out.contains("  ✓ ダイアログ > 置き換えた応答を返す"),
        "{out}"
    );
    // A dialog that is not replaced gets its default answer, and that is told.
    assert!(
        out.contains("  ✓ ダイアログ > 置き換えは次のテストに残らない"),
        "{out}"
    );
    assert!(
        out.contains("警告: msgBox（\"続けますか\"）は置き換えられていません"),
        "{out}"
    );
    assert!(
        out.contains("テスト 11 件: 成功 8、失敗 1、スキップ 1、未実装 1"),
        "{out}"
    );
    // The workbook of the failed test holds what the test wrote; the project's is untouched.
    let mut failed = Book::open(
        &dir.join("build/test/workbooks/report.test/rebuildReport _ 失敗するテスト.xlsx"),
    )
    .unwrap();
    assert_eq!(
        failed
            .get(0, at("D2"), ras_workbook::book::Read::Value)
            .unwrap(),
        vec![vec![Val::Num(6.0)]]
    );
    // What it started from (after `beforeAll`), for the editor to compare with.
    let mut start = Book::open(
        &dir.join("build/test/workbooks/report.test/.start/rebuildReport _ 失敗するテスト.xlsx"),
    )
    .unwrap();
    assert_eq!(
        start
            .get(0, at("D2"), ras_workbook::book::Read::Value)
            .unwrap(),
        vec![vec![Val::Empty]]
    );
    assert_eq!(
        start
            .get(0, at("G1"), ras_workbook::book::Read::Value)
            .unwrap(),
        vec![vec![text("prepared")]]
    );
    assert!(Book::open(&dir.join("Book.xlsx"))
        .unwrap()
        .cells(0, at("D1:G9"))
        .unwrap()
        .is_empty());
    // Tests are no part of what is built into the workbook.
    let (code, out, err) = ras(&dir, &["build"]);
    assert_eq!(code, 0, "{out}{err}");
    assert!(
        dir.join("build/Report.bas").is_file() && !dir.join("build/T_test_helper.bas").exists()
    );
    let (code, out, err) = ras(&dir, &["check"]);
    assert_eq!(code, 0, "{out}{err}");

    // By name; as JSON lines.
    let (code, out, err) = ras(&dir, &["test", "-t", "失敗する", "--reporter", "json"]);
    assert_eq!(code, 1, "{out}{err}");
    let events = results(&out);
    assert_eq!(
        events.iter().filter(|e| e["type"] == "test").count(),
        1,
        "{out}"
    );
    let failed = result(&events, "rebuildReport > 失敗するテスト");
    assert_eq!(failed["file"], "test/report.test.ras");
    assert_eq!(
        (failed["status"].as_str(), failed["line"].as_i64()),
        (Some("failed"), Some(40))
    );
    assert_eq!(
        failed["failure"],
        serde_json::json!({
            "kind": "expect", "matcher": "toBe", "expected": "7", "actual": "6", "message": "期待値 7、実際の値 6",
            "location": { "file": "test/report.test.ras", "line": 42, "column": 9 },
        })
    );
    assert_eq!(failed["printed"], serde_json::json!(["rows 3"]));
    assert_eq!(
        failed["workbook"],
        "build/test/workbooks/report.test/rebuildReport _ 失敗するテスト.xlsx"
    );
    assert_eq!(
        failed["diffs"][0]["workbook"],
        "build/test/workbooks/report.test/rebuildReport _ 失敗するテスト.xlsx"
    );
    assert!(failed["diffs"][0]["diff"].is_object(), "{out}");
    // The workbooks as they were are not left behind.
    assert!(!dir
        .join("build/test/workbooks/report.test/.before")
        .exists());
    let summary = events.iter().find(|e| e["type"] == "summary").unwrap();
    assert_eq!(
        (
            summary["tests"].as_i64(),
            summary["failed"].as_i64(),
            summary["passed"].as_i64()
        ),
        (Some(1), Some(1), Some(0))
    );

    // --ci: a dialog that is not replaced fails its test.
    let (code, out, _) = ras(
        &dir,
        &[
            "test",
            "test/report.test.ras",
            "-t",
            "ダイアログ",
            "--ci",
            "--reporter",
            "json",
        ],
    );
    assert_eq!(code, 1, "{out}");
    let events = results(&out);
    assert_eq!(
        result(&events, "ダイアログ > 置き換えた応答を返す")["status"],
        "passed"
    );
    let unanswered = result(&events, "ダイアログ > 置き換えは次のテストに残らない");
    assert_eq!(
        (
            unanswered["status"].as_str(),
            unanswered["failure"]["kind"].as_str()
        ),
        (Some("failed"), Some("error"))
    );

    // JUnit XML.
    let (code, out, _) = ras(
        &dir,
        &[
            "test",
            "test/report.test.ras",
            "-t",
            "rebuildReport",
            "--reporter",
            "junit",
        ],
    );
    assert_eq!(code, 1);
    assert!(
        out.contains(
            "<testsuite name=\"test/report.test.ras\" tests=\"5\" failures=\"1\" skipped=\"2\""
        ),
        "{out}"
    );
    assert!(
        out.contains("<failure message=\"toBe: 期待値 7、実際の値 6\">"),
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn test_matchers_replacements_hooks_and_the_workbook() {
    if !has_node() {
        return;
    }
    let dir = test_project("test-more");
    let (code, out, err) = ras(&dir, &["test", "test/more.test.ras", "--reporter", "json"]);
    assert_eq!(code, 1, "{out}{err}");
    let events = results(&out);
    for name in [
        "マッチャ > 値",
        "マッチャ > エラー",
        "置き換え > 手書き VBA と COM オブジェクト",
        "置き換え > 置き換えていない手書き VBA はエラー",
        "ブックとファイル > useWorkbook はブックの中身を置き換える",
        "ブックとファイル > 次のテストでは元に戻る",
        "ブックとファイル > tempDir は空のフォルダー",
        "フック > 内側 > 外側から順に実行する",
        "フック > 内側 > afterEach は内側から順に実行する",
    ] {
        let r = result(&events, name);
        assert_eq!(r["status"], "passed", "{name}: {r:#}");
    }
    // A failed matcher is not caught by the program's own `try`.
    let caught = result(&events, "マッチャ > try の中で失敗したマッチャも失敗になる");
    assert_eq!(
        (
            caught["status"].as_str(),
            caught["failure"]["matcher"].as_str()
        ),
        (Some("failed"), Some("toBe"))
    );
    assert_eq!(caught["printed"], serde_json::json!(["caught"]));
    // An error an event handler does not catch fails the test (spec §14.12.5).
    let event = result(
        &events,
        "ブックとファイル > イベント ハンドラのエラーはテストを失敗にする",
    );
    assert_eq!(event["status"], "failed");
    assert!(
        event["failure"]["description"]
            .as_str()
            .unwrap()
            .contains("Sheet1.Change"),
        "{event:#}"
    );
    // A failing `beforeAll` fails its tests without running them.
    let hook = result(&events, "フック > beforeAll の失敗 > 実行されない");
    assert_eq!(
        (
            hook["status"].as_str(),
            hook["failure"]["kind"].as_str(),
            hook["failure"]["hook"].as_str()
        ),
        (Some("failed"), Some("hook"), Some("beforeAll"))
    );
    assert_eq!(hook["printed"], serde_json::json!([]));
    let summary = events.iter().find(|e| e["type"] == "summary").unwrap();
    assert_eq!(
        (summary["passed"].as_i64(), summary["failed"].as_i64()),
        (Some(9), Some(3)),
        "{out}"
    );

    // `event-errors = "ignore"`: the error is told, the test passes.
    std::fs::write(dir.join("ras.toml"), "[project]\nname = \"Sales\"\nworkbook = \"Book.xlsx\"\n\n[test]\nevent-errors = \"ignore\"\n").unwrap();
    let (_, out, _) = ras(
        &dir,
        &[
            "test",
            "test/more.test.ras",
            "-t",
            "イベント",
            "--reporter",
            "json",
        ],
    );
    let events = results(&out);
    let event = result(
        &events,
        "ブックとファイル > イベント ハンドラのエラーはテストを失敗にする",
    );
    assert_eq!(event["status"], "passed", "{event:#}");
    assert!(
        event["warnings"][0]
            .as_str()
            .unwrap()
            .contains("H1 は書き換えられません"),
        "{event:#}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// `simulate(…)` in a test: what the user does raises its events, and the `@on` handlers run.
#[test]
fn test_simulates_what_the_user_does() {
    if !has_node() {
        return;
    }
    let sheet = r#"@on("Worksheet.Change")
function changed(target: Excel.Range) {
    if (target.column == 1) this.cells(target.row, 5).value = "changed";
    if (target.address == "$H$1") throw new Error("H1 は書き換えられません");
}
@on("Worksheet.BeforeDoubleClick")
function doubleClicked(target: Excel.Range, byref cancel: boolean) {
    debug.print("double", target.address(false, false));
    cancel = true;
}
"#;
    let book = r#"@on("Workbook.Open")
function opened() {
    debug.print("opened");
}
"#;
    let t = r#"test("入力", () => {
    simulate("enter:Sheet1!A6=E社");
    expect(Sheet1.range("E6").value).toBe("changed");
});
test("開く・ダブルクリック", () => {
    simulate("open", "double-click:Sheet1!B2");
    expect(printed()).toEqual(["opened", "double B2"]);
});
test("ハンドラのエラー", () => {
    simulate("enter:Sheet1!H1=x");
});
"#;
    let dir = project(
        "test-simulate",
        &mut sales(),
        &[
            ("objects/Sheet1.ras", sheet),
            ("objects/ThisWorkbook.ras", book),
            ("test/user.test.ras", t),
        ],
    );
    let (code, out, err) = ras(&dir, &["test", "--reporter", "json"]);
    assert_eq!(code, 1, "{out}{err}");
    let events = results(&out);
    assert_eq!(result(&events, "入力")["status"], "passed", "{out}");
    assert_eq!(
        result(&events, "開く・ダブルクリック")["status"],
        "passed",
        "{out}"
    );
    let failed = result(&events, "ハンドラのエラー");
    assert_eq!(failed["status"], "failed", "{out}");
    assert!(
        failed.to_string().contains("H1 は書き換えられません"),
        "{failed}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn test_each_takes_tuples_and_the_stand_in_keeps_the_print_area() {
    if !has_node() {
        return;
    }
    let t = r#"const rows: [string, int][] = [["A", 1], ["B", 2]];
test.each(rows)("行 %s", (name: string, n: int) => {
    expect(name.length).toBe(1);
    expect(n > 0).toBe(true);
});
test("印刷範囲", () => {
    expect(Sheet1.pageSetup.printArea).toBe("");
    Sheet1.pageSetup.printArea = "A1:C4";
    expect(Sheet1.pageSetup.printArea).toBe("$A$1:$C$4");
    Sheet1.pageSetup.centerFooter = "&P";
    expect(Sheet1.pageSetup.centerFooter).toBe("&P");
    Sheet1.pageSetup.printArea = "";
    expect(Sheet1.pageSetup.printArea).toBe("");
});
"#;
    let dir = project(
        "test-tuples-print-area",
        &mut sales(),
        &[
            ("src/report.ras", REPORT),
            ("objects/Sheet1.ras", SHEET1),
            ("test/more.test.ras", t),
        ],
    );
    let (code, out, err) = ras(&dir, &["test", "--reporter", "json"]);
    assert_eq!(code, 0, "{out}{err}");
    let events = results(&out);
    for name in ["行 A", "行 B", "印刷範囲"] {
        assert_eq!(result(&events, name)["status"], "passed", "{name}: {out}");
    }
    let _ = std::fs::remove_dir_all(&dir);
}

/// The first test of a file without `beforeAll` opens the workbook itself: what it started from
/// is the workbook's file (it was not open yet when the file started).
#[test]
fn test_diff_of_the_test_that_opened_the_workbook() {
    if !has_node() {
        return;
    }
    let t = r#"test("最初のテスト", () => {
    Sheet1.range("H2").value = 5;
    workbooks.add();
    expect(1).toBe(2);
});
"#;
    let dir = project(
        "test-diff-unopened",
        &mut sales(),
        &[("src/report.ras", REPORT), ("test/first.test.ras", t)],
    );
    let (code, out, err) = ras(&dir, &["test"]);
    assert_eq!(code, 1, "{out}{err}");
    assert!(
        out.contains("      テストの初めからの変更:\n        Sheet1:\n          H2\t（空） → 5\n"),
        "{out}"
    );
    assert!(dir
        .join("build/test/workbooks/first.test/.start/最初のテスト.xlsx")
        .is_file());
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn test_time_outs_only_and_what_test_files_may_hold() {
    if !has_node() {
        return;
    }
    let slow = "test(\"速い\", () => {\n    expect(1).toBe(1);\n});\ntest(\"終わらない\", () => {\n    let i = 0;\n    while (true) {\n        i = (i + 1) % 10;\n    }\n}, { timeout: 300 });\ntest(\"その後\", () => {\n    expect(1).toBe(1);\n});\n";
    let only = "test(\"a\", () => {\n    expect(1).toBe(2);\n});\ntest.only(\"b\", () => {\n    expect(1).toBe(1);\n});\ndescribe.skip(\"s\", () => {\n    test(\"c\", () => {\n        expect(1).toBe(2);\n    });\n});\n";
    let dir = project(
        "test-limits",
        &mut sales(),
        &[
            ("src/report.ras", REPORT),
            ("objects/Sheet1.ras", SHEET1),
            ("test/slow.test.ras", slow),
            ("test/only.test.ras", only),
        ],
    );

    // The file is given up at the time-out: the tests after it fail too (spec §14.12.4).
    let (code, out, err) = ras(&dir, &["test", "test/slow.test.ras", "--reporter", "json"]);
    assert_eq!(code, 1, "{out}{err}");
    let events = results(&out);
    assert_eq!(result(&events, "速い")["status"], "passed");
    let slow = result(&events, "終わらない");
    assert_eq!(
        (slow["status"].as_str(), slow["failure"]["kind"].as_str()),
        (Some("failed"), Some("timeout")),
        "{slow:#}"
    );
    assert_eq!(result(&events, "その後")["status"], "failed");

    // `only` runs alone; with --ci it is an error.
    let (code, out, err) = ras(&dir, &["test", "test/only.test.ras", "--reporter", "json"]);
    assert_eq!(code, 0, "{out}{err}");
    let events = results(&out);
    assert_eq!(
        (
            result(&events, "a")["status"].as_str(),
            result(&events, "b")["status"].as_str(),
            result(&events, "s > c")["status"].as_str()
        ),
        (Some("skipped"), Some("passed"), Some("skipped"))
    );
    let (code, _, err) = ras(&dir, &["test", "test/only.test.ras", "--ci"]);
    assert_eq!(code, 2);
    assert!(err.contains("`only` の付いたテストがあります"), "{err}");

    // --bail stops at the first failure.
    std::fs::write(
        dir.join("test/only.test.ras"),
        only.replace("test.only", "test"),
    )
    .unwrap();
    let (code, out, _) = ras(&dir, &["test", "--bail", "1", "--reporter", "json"]);
    assert_eq!(code, 1);
    let events = results(&out);
    assert_eq!(
        (
            result(&events, "a")["status"].as_str(),
            result(&events, "b")["status"].as_str()
        ),
        (Some("failed"), Some("skipped")),
        "{out}"
    );
    assert!(
        !events
            .iter()
            .any(|e| e["type"] == "file" && e["file"] == "test/slow.test.ras"),
        "{out}"
    );

    // What a test file may hold, and who may import whom.
    std::fs::write(
        dir.join("test/only.test.ras"),
        "const name = \"x\";\nSheet1.cells(1, 1).value = 1;\ndescribe(name, () => {});\ndescribe(\"d\", () => {\n    for (let i = 0; i < 2; i++) {}\n});\n@macro\nfunction m() {}\n",
    )
    .unwrap();
    std::fs::write(
        dir.join("test/helper.ras"),
        "export function twice(n: int): int {\n    return n * 2;\n}\n",
    )
    .unwrap();
    std::fs::write(
        dir.join("src/bad.ras"),
        "import { twice } from \"../test/helper\";\n",
    )
    .unwrap();
    let (code, _, err) = ras(&dir, &["test"]);
    assert_eq!(code, 2, "{err}");
    for expected in [
        "error[E0701]",
        "error[E0702]",
        "test/only.test.ras:2:1",
        "test/only.test.ras:5:5",
        "error[E0703]",
        "test/only.test.ras:3:10",
        "error[E0704]",
        "test/only.test.ras:7:1",
    ] {
        assert!(err.contains(expected), "{expected} is missing in:\n{err}");
    }
    // `ras check` reports the tests' problems too.
    let (code, _, err) = ras(&dir, &["check"]);
    assert_eq!(code, 1);
    assert!(
        err.contains("error[E0702]") && err.contains("error[E0701]"),
        "{err}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// `--inspect-brk` (debugging the tests): each test file waits for a debugger, and its
/// inspector's address and process are reported; a process ended there fails its tests.
#[test]
fn test_waits_for_a_debugger_with_inspect_brk() {
    if !has_node() {
        return;
    }
    use std::io::{BufRead, BufReader};
    let dir = project(
        "test-inspect",
        &mut sales(),
        &[
            ("src/report.ras", REPORT),
            ("objects/Sheet1.ras", SHEET1),
            (
                "test/a.test.ras",
                "test(\"a\", () => {\n    expect(1).toBe(1);\n});\n",
            ),
        ],
    );
    let mut child = Command::new(env!("CARGO_BIN_EXE_ras"))
        .args(["test", "--inspect-brk", "--reporter", "json"])
        .current_dir(&dir)
        .env_remove("RAS_NODE")
        .env("RAS_LANG", "ja")
        .env("RAS_BOOK_ADDON", addon())
        .stdout(std::process::Stdio::piped())
        .spawn()
        .expect("run ras");
    let mut lines = BufReader::new(child.stdout.take().unwrap()).lines();
    let inspector = lines
        .by_ref()
        .map_while(Result::ok)
        .map(|l| serde_json::from_str::<serde_json::Value>(&l).unwrap())
        .find(|e| e["type"] == "inspector")
        .expect("the inspector is reported");
    assert_eq!(inspector["file"], "test/a.test.ras");
    assert!(
        inspector["url"]
            .as_str()
            .unwrap()
            .starts_with("ws://127.0.0.1:"),
        "{inspector}"
    );
    // Nobody attaches: the test file waits. Ending its process fails its tests.
    let pid = inspector["pid"].as_u64().expect("the pid").to_string();
    let killed = if cfg!(windows) {
        Command::new("taskkill").args(["/F", "/PID", &pid]).status()
    } else {
        Command::new("kill").arg(&pid).status()
    };
    assert!(killed.unwrap().success());
    let rest: Vec<String> = lines.map_while(Result::ok).collect();
    let status = child.wait().unwrap();
    assert_eq!(status.code(), Some(2), "{rest:?}");
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn run_replaces_hand_written_vba_and_com_objects() {
    if !has_node() {
        return;
    }
    let main = r#"export function showTotal() {
    const total = application.run("LegacyTotal", 2, 3);
    debug.print("total", total);
    const conn = createObject("ADODB.Connection");
    conn.open("dsn");
    debug.print("state", conn.state);
}
"#;
    let mocks = r#"export function total(a: int, b: int): int {
    return a + b;
}

export class FakeConnection {
    state: int = 0;
    open(source: string) {
        this.state = 1;
    }
}
"#;
    let dir = project(
        "replace",
        &mut sales(),
        &[("src/main.ras", main), ("src/mocks.ras", mocks)],
    );

    // Without replacements both need Excel.
    let (code, _, err) = ras(&dir, &["run", "showTotal"]);
    assert_eq!(code, 1);
    assert!(err.contains("実行時エラー 445"), "{err}");

    let (code, out, err) = ras(
        &dir,
        &[
            "run",
            "showTotal",
            "--replace-run",
            "LegacyTotal=Mocks.total",
            "--replace-object",
            "ADODB.Connection=Mocks.FakeConnection",
        ],
    );
    assert_eq!(code, 0, "{out}{err}");
    assert!(
        out.contains("total 5\n") && out.contains("state 1\n"),
        "{out}"
    );

    let (code, _, err) = ras(
        &dir,
        &[
            "run",
            "showTotal",
            "--replace-run",
            "LegacyTotal=Mocks.nothing",
        ],
    );
    assert_eq!(code, 1);
    assert!(
        err.contains("置き換え `Mocks.nothing` が見つかりません"),
        "{err}"
    );
    let (code, _, err) = ras(&dir, &["run", "showTotal", "--replace-run", "LegacyTotal"]);
    assert_eq!(code, 2);
    assert!(err.contains("`名前=モジュール名.関数名` の形"), "{err}");
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn diagnostics_as_json_and_explained() {
    let dir = project("json", &mut sales(), &[("src/main.ras", "export function f() {\n    const ws = Sheet1;\n    ws.Cells(1, 1).value = \"a\" - 1;\n}\n")]);
    let (code, out, err) = ras(&dir, &["check", "--message-format", "json"]);
    assert_eq!(code, 1, "{err}");
    let lines: Vec<serde_json::Value> = out
        .lines()
        .map(|l| serde_json::from_str(l).unwrap())
        .collect();
    assert_eq!(lines.len(), 2, "{out}");
    assert_eq!(
        lines[0],
        serde_json::json!({
            "type": "diagnostic", "code": "W0304", "severity": "warning", "file": "src/main.ras",
            "message": "`Cells` は RAS では `cells` と書きます（Excel / VBA のメンバーは camelCase で参照します）",
            "range": { "start": { "line": 3, "column": 8 }, "end": { "line": 3, "column": 13 } },
            "fixes": [{ "file": "src/main.ras", "newText": "cells", "range": { "start": { "line": 3, "column": 8 }, "end": { "line": 3, "column": 13 } } }],
            "explain": "ras explain W0304",
        })
    );
    assert_eq!(
        (
            lines[1]["code"].as_str(),
            lines[1]["severity"].as_str(),
            lines[1]["range"]["start"]["line"].as_i64()
        ),
        (Some("E0387"), Some("error"), Some(3))
    );
    // The other commands that compile write them the same way.
    let (code, out, _) = ras(&dir, &["build", "--message-format", "json"]);
    assert_eq!(code, 1);
    assert!(
        out.lines().any(|l| l.contains("\"code\":\"E0387\"")),
        "{out}"
    );
    // People are pointed to the explanations.
    let (_, _, err) = ras(&dir, &["check"]);
    assert!(
        err.contains("error[E0387]") && err.contains("ras explain E0387"),
        "{err}"
    );

    let (code, out, _) = ras(&dir, &["explain", "e0387"]);
    assert_eq!(code, 0);
    assert!(out.starts_with("E0387 — 数値が必要（エラー）\n"), "{out}");
    let (code, out, _) = ras(&dir, &["explain"]);
    assert_eq!(code, 0);
    assert!(out.contains("W0304  VBA の綴りの名前\n"), "{out}");
    let (code, _, err) = ras(&dir, &["explain", "E9999"]);
    assert_eq!(code, 2);
    assert!(
        err.contains("`E9999` という診断のコードはありません"),
        "{err}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// `stdlib/standin.json` is what `tools/standin/members.js` lists from the stand-in itself.
#[test]
fn stand_in_members_are_up_to_date() {
    if !has_node() {
        return;
    }
    let dir = project(
        "standin-list",
        &mut sales(),
        &[("src/main.ras", "export function f() {\n}\n")],
    );
    let (code, _, err) = ras(&dir, &["build", "--target", "js"]);
    assert_eq!(code, 0, "{err}");
    let repo = Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    let out = Command::new("node")
        .arg(repo.join("tools/standin/members.js"))
        .arg(dir.join("build/debug"))
        .env("RAS_BOOK_ADDON", addon())
        .env("RAS_LANG", "ja")
        .output()
        .expect("node");
    assert!(
        out.status.success(),
        "{}",
        String::from_utf8_lossy(&out.stderr)
    );
    let listed = String::from_utf8_lossy(&out.stdout).replace("\r\n", "\n");
    let file = repo.join("crates/ras-compiler/stdlib/standin.json");
    if std::env::var_os("RAS_UPDATE_STANDIN").is_some() {
        std::fs::write(&file, &listed).unwrap();
    }
    let committed = std::fs::read_to_string(&file)
        .unwrap()
        .replace("\r\n", "\n");
    assert!(committed == listed, "crates/ras-compiler/stdlib/standin.json is out of date: run this test with RAS_UPDATE_STANDIN=1");
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn check_warns_about_what_the_stand_in_lacks() {
    let source = r#"export function f() {
    const ws = Sheet1;
    ws.range("A1").value = application.max(1, 2) + worksheets.count;
    ws.range("A1").font.bold = true;
    ws.range("A1").removeSubtotal();
    ws.queryTables.count;
    const file = application.getOpenFilename();
    application.run("Legacy");
    const conn = createObject("ADODB.Connection");
    const dict = new Scripting.Dictionary();
    debug.print(format(now(), "yyyy"), file, dict.count);
    application.run("main.f");
    application.onTime(now(), "f");
    debug.print(getObject(className: "Excel.Application").name, getObject("", "Scripting.Dictionary").count, getObject(className: "Word.Application").name);
}
"#;
    let dir = project("standin", &mut sales(), &[("src/main.ras", source)]);
    // Not by default: the program is VBA for Excel.
    let (code, _, err) = ras(&dir, &["check"]);
    assert_eq!(code, 0, "{err}");
    assert!(!err.contains("W051"), "{err}");

    let (code, out, _) = ras(
        &dir,
        &["check", "--target", "stand-in", "--message-format", "json"],
    );
    assert_eq!(code, 0, "warnings only: {out}");
    let found: Vec<(String, i64)> = out
        .lines()
        .filter_map(|l| serde_json::from_str::<serde_json::Value>(l).ok())
        .filter(|d| d["code"].as_str().is_some_and(|c| c.starts_with("W051")))
        .map(|d| {
            (
                d["code"].as_str().unwrap().to_string(),
                d["range"]["start"]["line"].as_i64().unwrap(),
            )
        })
        .collect();
    assert_eq!(
        found,
        vec![
            ("W0510".to_string(), 5),
            ("W0510".to_string(), 6),
            ("W0511".to_string(), 7),
            ("W0511".to_string(), 8),
            ("W0512".to_string(), 9),
            ("W0512".to_string(), 14)
        ],
        "{out}"
    );

    // Or always, from ras.toml.
    std::fs::write(
        dir.join("ras.toml"),
        "[project]\nname = \"Sales\"\nworkbook = \"Book.xlsx\"\n\n[lint]\nstand-in = true\n",
    )
    .unwrap();
    let (_, _, err) = ras(&dir, &["check"]);
    assert!(
        err.contains(
            "warning[W0510]: `removeSubtotal` は Excel 互換レイヤーの `Range` にありません"
        ),
        "{err}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// The formats whose settings the stand-in does not save, the shapes, and what it cannot do by
/// the values of the arguments.
#[test]
fn check_warns_about_formats_shapes_functions_and_arguments() {
    let source = r#"export function f() {
    const ws = Sheet1;
    ws.range("A1").font.bold = true;
    ws.range("A1").interior.themeColor = 5;
    ws.pageSetup.printArea = "A1:B2";
    ws.tab.themeColor = 5;
    ws.shapes.item(1).duplicate();
    ws.shapes.item(1).topLeftCell.row;
    application.worksheetFunction.vLookup(1, ws.range("A1:B2"), 2, false);
    ws.copy();
    ws.copy(after: ws);
    ws.range("A1").autoFilter(1, rgb(255, 0, 0), xlFilterCellColor);
    ws.range("A1").autoFilter(1, ">1", xlAnd);
    ws.sort.sortFields.add(ws.range("A1"), xlSortOnValues, xlAscending, "a,b");
    ws.sort.sortFields.add(ws.range("A1"), xlSortOnCellColor);
    ws.range("A1").characters(1, 2).font.bold = true;
    ws.range("A1").phonetic.font.bold = true;
    ws.sort.sortFields.item(1).dataOption = xlSortNormal;
    ws.listObjects.item(1).listRows.add();
    activeWindow.zoom = 80;
}
"#;
    let dir = project("standin-more", &mut sales(), &[("src/main.ras", source)]);
    let (code, out, _) = ras(
        &dir,
        &["check", "--target", "stand-in", "--message-format", "json"],
    );
    assert_eq!(code, 0, "warnings only: {out}");
    let found: Vec<(String, i64)> = out
        .lines()
        .filter_map(|l| serde_json::from_str::<serde_json::Value>(l).ok())
        .filter(|d| d["code"].as_str().is_some_and(|c| c.starts_with("W051")))
        .map(|d| {
            (
                d["code"].as_str().unwrap().to_string(),
                d["range"]["start"]["line"].as_i64().unwrap(),
            )
        })
        .collect();
    assert_eq!(
        found,
        vec![
            ("W0513".to_string(), 4),
            ("W0513".to_string(), 6),
            ("W0510".to_string(), 7),
            // `ws.copy()` makes a new workbook on RAS too; a filter and a sort by a color are
            // the stand-in's, a sort by a custom list is not.
            ("W0514".to_string(), 14),
            // The objects of the stand-in made as it goes (`ListRows`; a `SortField` has
            // `dataOption`; `Phonetic.Font` is a format, as `Characters.Font`).
            ("W0510".to_string(), 19),
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// The members of the objects the type definitions type by their class (`Range.Areas`,
/// `Worksheet.HPageBreaks`, `Worksheet.Tab`, `Range.DisplayFormat`…): what the stand-in lacks
/// warns, what it has does not.
#[test]
fn check_warns_about_members_of_page_breaks_areas_tabs_and_other_objects() {
    let source = r#"export function f() {
    const ws = Sheet1;
    ws.hPageBreaks.item(1).dragOff(xlDown, 1);
    debug.print(ws.hPageBreaks(1).location.row, ws.vPageBreaks.item(1).extent, ws.hPageBreaks.count);
    ws.range("A1").areas.item(1).value = 1;
    debug.print(ws.range("A1").areas.parent);
    ws.tab.color = rgb(1, 2, 3);
    ws.tab.colorIndex = 3;
    debug.print(ws.range("A1").displayFormat.font.bold, ws.range("A1").displayFormat.numberFormat);
    debug.print(ws.range("A1").displayFormat.wrapText);
    ws.outline.showLevels(1);
    debug.print(ws.autoFilter.filters.item(1).on, ws.autoFilter.filters(1).criteria1);
    ws.shapes.item(1).controlFormat.dropDownLines = 8;
    ws.range("A1").formatConditions.add(xlExpression, formula1: "=1").stopIfTrue = true;
    ws.range("A1").formatConditions.add(xlExpression, formula1: "=1").setFirstPriority();
    for (const a of ws.range("A1").areas) a.value = 2;
    const s: Excel.SeriesCollection = ws.chartObjects(1).chart.seriesCollection();
    debug.print(s.item(1).formula, s.item(1).markerSize, ws.oleObjects().item(1).linkedCell);
}
"#;
    let dir = project("standin-typed", &mut sales(), &[("src/main.ras", source)]);
    let (code, out, _) = ras(
        &dir,
        &["check", "--target", "stand-in", "--message-format", "json"],
    );
    assert_eq!(code, 0, "warnings only: {out}");
    let found: Vec<(String, i64)> = out
        .lines()
        .filter_map(|l| serde_json::from_str::<serde_json::Value>(l).ok())
        .filter(|d| d["code"].as_str().is_some_and(|c| c.starts_with("W051")))
        .map(|d| {
            (
                d["code"].as_str().unwrap().to_string(),
                d["range"]["start"]["line"].as_i64().unwrap(),
            )
        })
        .collect();
    assert_eq!(
        found,
        vec![
            // `Areas.Parent`
            ("W0510".to_string(), 6),
            // `Tab.ColorIndex` is only remembered while the program runs.
            ("W0513".to_string(), 8),
            // `DisplayFormat.WrapText`
            ("W0510".to_string(), 10),
            // `Filter.Criteria1`
            ("W0510".to_string(), 12),
            // `ControlFormat.DropDownLines`
            ("W0510".to_string(), 13),
            // `FormatCondition.SetFirstPriority`
            ("W0510".to_string(), 15),
            // `Series.MarkerSize`
            ("W0510".to_string(), 18),
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// Named arguments of calls whose callee is known only when it runs (`any`): put in the places
/// of the parameters of those names, as VBA does; a name the callee has not is Excel's error
/// 1004 for Excel's objects and 448 for the others (measured with Excel 2021).
#[test]
fn late_bound_calls_take_named_arguments() {
    if !has_node() {
        return;
    }
    let source = r#"class Calc {
    minus(a: int, b: int): int {
        return a - b;
    }
}

function names(wb: Excel.Workbook): string {
    let out = "";
    for (const ws of wb.worksheets) out += ws.name + ",";
    return out;
}

export function go() {
    const wb = workbooks.add();
    while (wb.worksheets.count < 3) wb.worksheets.add();
    const first: any = wb.worksheets(1);
    first.copy(after: wb.worksheets(3));
    debug.print(names(wb));
    const r: any = wb.worksheets(1).range("A1:A3");
    r.offset(columnOffset: 1, rowOffset: 1).value = 7;
    debug.print(wb.worksheets(1).range("B2").value, isEmpty(wb.worksheets(1).range("C2").value));
    const c: any = new Calc();
    debug.print(c.minus(b: 1, a: 5));
    try {
        first.copy(where: wb.worksheets(1));
    } catch (e) {
        debug.print(e.code);
    }
    try {
        c.minus(z: 1, a: 5);
    } catch (e) {
        debug.print(e.code);
    }
    wb.close(false);
}
"#;
    let dir = project(
        "standin-named-args",
        &mut sales(),
        &[("src/main.ras", source)],
    );
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "Sheet3,Sheet2,Sheet1,Sheet3 (2),",
            "7 true",
            "4",
            "1004",
            "448",
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// `Sheets(Array(...))` on the stand-in, as Excel 2021 does it: copied and moved in the order
/// of the workbook, their references to each other the copies'; a copy of a sheet with code
/// has its events, with `this` the copy and the module's variables its own (those of the
/// sheet when it was copied).
#[test]
fn the_stand_in_copies_groups_of_sheets_and_the_code_of_sheets() {
    if !has_node() {
        return;
    }
    let sheet1 = r#"let count = 0;

@on("Worksheet.Change")
function onChange(target: Excel.Range) {
    count = count + 1;
    application.enableEvents = false;
    this.range("Z1").value = `${this.name}:${target.address(false, false)}:${count}`;
    application.enableEvents = true;
}

@on("Worksheet.Activate")
function onActivate() {
    this.range("Z2").value = `activated ${this.name}`;
}
"#;
    let source = r#"function group(wb: Excel.Workbook, a: any): Excel.Sheets {
    const g: any = wb.worksheets(a);
    return g;
}

function names(wb: Excel.Workbook): string {
    let out = "";
    for (const ws of wb.worksheets) out += ws.name + ",";
    return out;
}

export function go() {
    const ws = Sheet1;
    ws.range("A1").value = 1;
    ws.copy(after: ws);
    const c = thisWorkbook.worksheets(2);
    debug.print(c.name, c.range("Z2").value);
    c.range("B2").value = 5;
    debug.print(c.range("Z1").value, ws.range("Z1").value);
    ws.range("A2").value = 2;
    debug.print(ws.range("Z1").value);
    c.delete();

    const wb = workbooks.add();
    wb.worksheets(1).name = "A";
    wb.worksheets.add(after: wb.worksheets(1)).name = "B";
    wb.worksheets.add(after: wb.worksheets(2)).name = "C";
    wb.worksheets("A").range("A1").formula = "=B!A1+C!A1";
    wb.worksheets("B").range("A1").value = 10;
    wb.worksheets("C").range("A1").value = 5;
    const g = group(wb, array("C", "A"));
    debug.print(g.count, g.item(1).name);
    g.copy(after: wb.worksheets("B"));
    debug.print(names(wb), activeSheet.name, wb.worksheets("A (2)").range("A1").formula);
    group(wb, array("A", "C")).move(after: wb.worksheets(wb.worksheets.count));
    debug.print(names(wb));
    group(wb, array("A (2)", "C (2)")).delete();
    debug.print(names(wb));
    group(wb, array("A", "B")).copy();
    const n = activeWorkbook;
    debug.print(names(n), n.worksheets("A").range("A1").formula, n.worksheets("A").range("A1").value);
    group(wb, array("A", "C")).move(before: n.worksheets(1));
    debug.print(names(n), names(wb), wb.worksheets("B").parent.name);
    try {
        group(wb, array("B", "Z"));
    } catch (e) {
        debug.print(e.code);
    }
}
"#;
    let dir = project(
        "standin-sheet-groups",
        &mut sales(),
        &[("src/main.ras", source), ("objects/Sheet1.ras", sheet1)],
    );
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            // The copy is activated, with the code of Sheet1.
            "Sheet1 (2) activated Sheet1 (2)",
            // Its own count, from Sheet1's (1).
            "Sheet1 (2):B2:2 Sheet1:A1:1",
            "Sheet1:A2:2",
            "2 C",
            // In the order of the workbook; A (2) refers to C (2).
            "A,B,A (2),C (2),C, A (2) =B!A1+'C (2)'!A1",
            "B,A (2),C (2),A,C,",
            "B,A,C,",
            // Into a new workbook (B then A): C is in the first one.
            "B,A, =B!A1+[Book1]C!A1 15",
            // Before B of that workbook: A is `A (2)` there.
            "A (2),C,B,A, B, Book1",
            "9",
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// `Worksheet.Copy` / `Move` to another workbook or a new one on the stand-in, as Excel 2021
/// does them: the new workbook's name, the copy's name, the names that come with it, the
/// active workbook and sheet; moving the only sheet of a workbook closes it; what refers to the
/// first workbook is an external reference.
#[test]
fn the_stand_in_copies_and_moves_sheets_to_other_workbooks() {
    if !has_node() {
        return;
    }
    let source = r#"export function go() {
    const ws = Sheet1;
    ws.copy();
    const n = activeWorkbook;
    debug.print(workbooks.count, n.name, n.worksheets.count, activeSheet.name, n.worksheets(1).range("C5").value, n.names.count, n.names(1).refersTo);
    ws.copy(after: n.worksheets(1));
    debug.print(n.worksheets.count, activeSheet.name, activeSheet.parent.name, activeSheet.range("C2").formula, n.names.count);
    const t = thisWorkbook.worksheets.add();
    t.range("A1").value = 5;
    thisWorkbook.activate();
    t.move(before: n.worksheets(1));
    debug.print(thisWorkbook.worksheets.count, n.worksheets(1).name, n.worksheets(1).range("A1").value, t.parent.name, activeWorkbook.name, activeSheet.name);
    const u = thisWorkbook.worksheets.add();
    u.range("A1").formula = "=Sheet1!A2";
    u.copy();
    debug.print(workbooks.count, activeWorkbook.name, activeSheet.range("A1").formula, activeSheet.range("A1").value, ubound(activeWorkbook.linkSources(xlExcelLinks)));
    activeWorkbook.close(false);
    const m = workbooks.add();
    m.worksheets(1).move(after: n.worksheets(n.worksheets.count));
    debug.print(workbooks.count, n.worksheets.count, n.worksheets(4).name, activeWorkbook.name);
}
"#;
    let dir = project(
        "standin-sheet-copy",
        &mut sales(),
        &[("src/main.ras", source)],
    );
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            // The copy alone in `Book1`, with the name that refers to it.
            "2 Book1 1 Sheet1 1000 1 =Sheet1!$C$5",
            // Again: `Sheet1 (2)`, its `合計` its own (the workbook has another).
            "2 Sheet1 (2) Book1 =B2*100 2",
            // Moved: the object is the sheet in its new workbook, which is active.
            "1 Sheet2 5 Book1 Book1 Sheet2",
            // A reference to another sheet is an external one, to the workbook still open.
            "3 Book2 =[Book.xlsx]Sheet1!A2 りんご 1",
            "2 4 Sheet1 (3) Book1",
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// `window.DATA` of a page of `ras book view`.
fn view_data(page: &str) -> serde_json::Value {
    let tag = "<script id=\"ras-data\" type=\"application/json\">";
    let start = page.find(tag).expect("the data of the page") + tag.len();
    let end = page[start..].find("</script>").unwrap() + start;
    serde_json::from_str(&page[start..end]).unwrap()
}

#[test]
fn book_view_draws_the_sheets_and_marks_changes() {
    let dir = temp_dir("view");
    let mut a = sales();
    a.set_format(0, at("A1:C1"), "font.bold", &Val::Bool(true))
        .unwrap();
    a.set_format(
        0,
        at("A1:C1"),
        "interior.color",
        &Val::Num(0x41_7C_10 as f64),
    )
    .unwrap();
    a.set_number_format(0, at("C2:C5"), "#,##0").unwrap();
    a.merge_cells(0, at("E1:F2"), false).unwrap();
    a.save(&dir.join("a.xlsx")).unwrap();
    a.set_values(0, at("B3"), &[vec![Val::Num(70.0)]]).unwrap();
    a.save(&dir.join("b.xlsx")).unwrap();

    let (code, out, err) = ras(
        &dir,
        &["book", "view", "b.xlsx", "--diff", "a.xlsx", "--stdout"],
    );
    assert_eq!(code, 0, "{err}");
    assert!(
        out.starts_with("<!doctype html>") && out.contains("<div id=\"grid\">"),
        "{}",
        &out[..200.min(out.len())]
    );
    let data = view_data(&out);
    assert_eq!(data["file"], "b.xlsx");
    let sheet = &data["sheets"][0];
    assert_eq!(
        (
            sheet["name"].as_str(),
            sheet["rows"].as_i64(),
            sheet["cols"].as_i64()
        ),
        (Some("Sheet1"), Some(5), Some(6)),
        "{sheet:#}"
    );
    let cell = |a1: (i64, i64)| {
        sheet["cells"]
            .as_array()
            .unwrap()
            .iter()
            .find(|c| c["r"] == a1.0 && c["c"] == a1.1)
            .cloned()
            .unwrap()
    };
    let style = |c: &serde_json::Value| {
        sheet["styles"][c["s"].as_u64().unwrap() as usize]
            .as_str()
            .unwrap()
            .to_string()
    };
    // A1: bold on a green fill.
    let a1 = cell((0, 0));
    assert_eq!(a1["t"], "商品");
    assert!(
        style(&a1).contains("font-weight:bold") && style(&a1).contains("background:#107C41"),
        "{}",
        style(&a1)
    );
    // C3: what the cell shows, its formula, and numbers to the right.
    let c3 = cell((2, 2));
    assert_eq!(
        (c3["t"].as_str(), c3["f"].as_str(), c3["k"].as_str()),
        (Some("7,000"), Some("=B3*100"), Some("number"))
    );
    assert!(style(&c3).contains("text-align:right"), "{}", style(&c3));
    assert_eq!(sheet["merges"], serde_json::json!([[0, 4, 1, 5]]));
    // The grid goes on past the cells; no drawing, no objects.
    assert_eq!(
        (
            sheet["maxRows"].as_u64(),
            sheet["maxCols"].as_u64(),
            sheet["gridLines"].as_bool()
        ),
        (Some(1_048_576), Some(16_384), Some(true))
    );
    assert_eq!(sheet["objects"], serde_json::json!([]));
    // What changed since a.xlsx, for the marks and the list.
    assert_eq!(data["diff"]["before"], "a.xlsx");
    let changed: Vec<&str> = data["diff"]["changes"]["Sheet1"]
        .as_array()
        .unwrap()
        .iter()
        .map(|c| c["a"].as_str().unwrap())
        .collect();
    assert_eq!(changed, vec!["B3", "C3", "C5"]);
    assert_eq!(
        data["diff"]["changes"]["Sheet1"][0],
        serde_json::json!({ "a": "B3", "before": "5", "after": "70", "bt": "5", "at": "70" })
    );

    // The drawings of another workbook (the one a run read).
    let (code, _, err) = ras(
        &dir,
        &["book", "view", "b.xlsx", "--drawings", "a.xlsx", "--stdout"],
    );
    assert_eq!(code, 0, "{err}");

    // Into a file; the limit on rows is told.
    let (code, out, err) = ras(&dir, &["book", "view", "b.xlsx", "-o", "out/b.html"]);
    assert_eq!(code, 0, "{err}");
    assert!(out.contains("b.html を作成しました"), "{out}");
    let page = std::fs::read_to_string(dir.join("out/b.html")).unwrap();
    assert_eq!(view_data(&page)["diff"], serde_json::Value::Null);
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn run_view_and_the_snapshot_of_a_stopped_run() {
    if !has_node() {
        return;
    }
    let dir = project(
        "run-view",
        &mut sales(),
        &[("src/report.ras", REPORT), ("objects/Sheet1.ras", SHEET1)],
    );
    let (code, out, err) = ras(&dir, &["run", "rebuildReport", "--view"]);
    assert_eq!(code, 0, "{out}{err}");
    assert!(
        out.contains("グリッド表示: build/view/Book.html")
            || out.contains("グリッド表示: build\\view\\Book.html"),
        "{out}"
    );
    let data = view_data(&std::fs::read_to_string(dir.join("build/view/Book.html")).unwrap());
    assert_eq!(
        data["diff"]["changes"]["Sheet1"].as_array().unwrap().len(),
        3,
        "{:#}",
        data["diff"]
    );

    // The editor asks the stopped program for its workbooks (`$rasBookSnapshot`), then draws them.
    let script = dir.join("snapshot.js");
    std::fs::write(
        &script,
        r#"const path = require("path");
const dir = path.join(__dirname, "build", "debug");
const $rt = require(path.join(dir, "ras-runtime.js"));
$rt.configure({ manifest: { workbook: "Book.xlsx" }, root: __dirname, book: process.env.RAS_BOOK_ADDON, saveOnExit: false });
$rt.hooks.note = () => {};
$rt.hooks.print = () => {};
require(path.join(dir, "report.js"));
const out = path.join(__dirname, "snap");
console.log($rasBookSnapshot(out));
$rt.run("Report.rebuildReport");
console.log($rasBookSnapshot(out));
"#,
    )
    .unwrap();
    let run = Command::new("node")
        .arg(&script)
        .env("RAS_BOOK_ADDON", addon())
        .env("RAS_LANG", "ja")
        .output()
        .expect("node");
    assert!(
        run.status.success(),
        "{}",
        String::from_utf8_lossy(&run.stderr)
    );
    // Nothing before the program used a workbook; then the project's workbook.
    assert_eq!(
        String::from_utf8_lossy(&run.stdout).replace("\r\n", "\n"),
        "0\n1\n"
    );
    let list: serde_json::Value =
        serde_json::from_str(&std::fs::read_to_string(dir.join("snap/snapshot.json")).unwrap())
            .unwrap();
    assert_eq!(
        (
            list["books"][0]["name"].as_str(),
            list["books"][0]["file"].as_str(),
            list["books"][0]["project"].as_bool()
        ),
        (Some("Book.xlsx"), Some("book-0.xlsx"), Some(true))
    );
    let (code, page, err) = ras(
        &dir,
        &[
            "book",
            "view",
            "snap/book-0.xlsx",
            "--diff",
            "Book.xlsx",
            "--title",
            "Book.xlsx",
            "--stdout",
        ],
    );
    assert_eq!(code, 0, "{err}");
    let data = view_data(&page);
    assert_eq!(
        (data["file"].as_str(), data["diff"]["before"].as_str()),
        (Some("Book.xlsx"), Some("前回"))
    );
    assert_eq!(
        data["diff"]["changes"]["Sheet1"][0],
        serde_json::json!({ "a": "D2", "before": "（空）", "after": "6", "bt": "", "at": "6" })
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// The run mode of the editor's sheet panel (`ras-main.js --serve`): what the user does on the
/// page raises the program's events on the stand-in, and each request is answered on a line of
/// its own, after what the handlers printed.
#[test]
fn run_mode_of_the_sheet_panel_raises_the_events_of_what_the_user_does() {
    if !has_node() {
        return;
    }
    let dir = project("serve", &mut sales(), &[]);
    let ops = r#"[{"op":"activeX","sheet":"Sheet1","control":"commandButton","at":"F2","name":"CommandButton1","text":"押す"},{"op":"control","sheet":"Sheet1","control":"button","at":"F6","text":"ボタン"}]"#;
    let (code, _, err) = ras(&dir, &["book", "edit", "Book.xlsx", "--op", ops]);
    assert_eq!(code, 0, "{err}");
    // The form control's name, as the workbook has it ("ボタン 2").
    let (_, page, _) = ras(&dir, &["book", "view", "Book.xlsx", "--stdout"]);
    let data = view_data(&page);
    let button = data["sheets"][0]["objects"]
        .as_array()
        .unwrap()
        .iter()
        .find(|o| o["activex"].is_null())
        .and_then(|o| o["name"].as_str())
        .unwrap()
        .to_string();
    std::fs::create_dir_all(dir.join("objects")).unwrap();
    std::fs::write(
        dir.join("objects/Sheet1.ras"),
        format!(
            r#"@on("Worksheet.Change")
function changed(target: Excel.Range) {{
    debug.print("Change", target.address(false, false));
    if (target.column == 1) this.cells(target.row, 8).value = "seen";
}}

@on("Worksheet.SelectionChange")
function selected(target: Excel.Range) {{
    debug.print("SelectionChange", target.address(false, false));
}}

@on("Worksheet.Activate")
function entered() {{
    debug.print("Activate");
}}

@on("Worksheet.BeforeDoubleClick")
function doubleClicked(target: Excel.Range, byref cancel: boolean) {{
    debug.print("BeforeDoubleClick", target.address(false, false));
    cancel = true;
}}

@on("CommandButton1.Click")
function pushed() {{
    this.range("E1").value = "clicked";
}}

@on("CommandButton1.MouseDown")
function pressed(button: int, shift: int, x: float, y: float) {{
    debug.print("MouseDown", button, shift, x, y);
}}

@on("{button}.Click")
function buttonClicked() {{
    this.range("E2").value = "button";
}}
"#
        ),
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["build", "--target", "js"]);
    assert_eq!(code, 0, "{out}{err}");
    let requests = [
        r#"{"id":1,"op":"start"}"#.to_string(),
        r#"{"id":2,"op":"select","sheet":"Sheet1","range":"A6","active":"A6"}"#.to_string(),
        r#"{"id":3,"op":"enter","sheet":"Sheet1","ranges":["A6"],"text":"E社"}"#.to_string(),
        r#"{"id":4,"op":"select","sheet":"Sheet1","range":"A6","active":"A6"}"#.to_string(),
        r#"{"id":5,"op":"doubleClick","sheet":"Sheet1","range":"C3"}"#.to_string(),
        r#"{"id":6,"op":"control","sheet":"Sheet1","object":"CommandButton1","events":[{"event":"MouseDown","args":[1,0,3,4]},{"event":"Click"}]}"#.to_string(),
        format!(r#"{{"id":7,"op":"macro","sheet":"Sheet1","object":"{button}","macro":""}}"#),
        r#"{"id":8,"op":"macro","sheet":"Sheet1","object":"","macro":"Sheet1.nothing"}"#.to_string(),
    ];
    let mut child = Command::new("node")
        .arg(dir.join("build/debug/ras-main.js"))
        .arg("--serve")
        .arg(dir.join("snap"))
        .current_dir(&dir)
        .env("RAS_BOOK_ADDON", addon())
        .env("RAS_LANG", "ja")
        .stdin(std::process::Stdio::piped())
        .stdout(std::process::Stdio::piped())
        .stderr(std::process::Stdio::piped())
        .spawn()
        .expect("node");
    {
        use std::io::Write;
        let mut stdin = child.stdin.take().unwrap();
        stdin
            .write_all(format!("{}\n", requests.join("\n")).as_bytes())
            .unwrap();
    }
    let run = child.wait_with_output().unwrap();
    assert!(
        run.status.success(),
        "{}",
        String::from_utf8_lossy(&run.stderr)
    );
    let stdout = String::from_utf8_lossy(&run.stdout).replace("\r\n", "\n");
    let mut printed = Vec::new();
    let mut replies = Vec::new();
    for line in stdout.lines() {
        match line.strip_prefix("\u{1e}RAS ") {
            Some(json) => replies.push(serde_json::from_str::<serde_json::Value>(json).unwrap()),
            // (Not what the run time notes: `[ras] Excel を使わずに RAS 上で実行します…`.)
            None if !line.starts_with("[ras]") => printed.push(line.to_string()),
            None => {}
        }
    }
    // In Excel's order; the same selection again raises nothing.
    assert_eq!(
        printed,
        [
            "SelectionChange A6",
            "Change A6",
            "BeforeDoubleClick C3",
            "MouseDown 1 0 3 4",
            // (What the handlers of the buttons wrote.)
            "Change E1",
            "Change E2",
        ],
        "{stdout}"
    );
    assert_eq!(replies.len(), 8, "{stdout}");
    assert!(replies[..7].iter().all(|r| r["ok"] == true), "{stdout}");
    assert_eq!(replies[4]["cancel"], true);
    assert_eq!(replies[5]["handled"], true);
    assert_eq!(replies[1]["where"]["cell"], "A6");
    // Each change of the workbook is a new revision.
    let rev = |i: usize| replies[i]["rev"].as_i64().unwrap();
    assert!(
        rev(2) > rev(1) && rev(5) > rev(4) && rev(6) > rev(5),
        "{stdout}"
    );
    // A macro that is nowhere: the request fails, the program goes on.
    assert_eq!(replies[7]["ok"], false);
    // The workbook as the program left it, for the panel to draw.
    let (code, dump, err) = ras(
        &dir,
        &["book", "dump", "snap/book-0.xlsx", "--sheet", "Sheet1"],
    );
    assert_eq!(code, 0, "{err}");
    for text in ["E社", "seen", "clicked", "button"] {
        assert!(dump.contains(text), "{text}: {dump}");
    }

    // The same from the command line: `ras run --event` (no function: only the handlers).
    let (code, out, err) = ras(
        &dir,
        &[
            "run",
            "--event",
            "open",
            "--event",
            "select:Sheet1!A6",
            "--event",
            "enter:Sheet1!A6=F社",
            "--event",
            "double-click:Sheet1!C3",
            "--event",
            "click:Sheet1!CommandButton1",
            "--event",
            &format!("click:Sheet1!{button}"),
        ],
    );
    assert_eq!(code, 0, "{out}{err}");
    for line in ["SelectionChange A6", "Change A6", "BeforeDoubleClick C3"] {
        assert!(out.contains(line), "{line}: {out}");
    }
    for cell in ["A6", "H6", "E1", "E2"] {
        assert!(out.contains(cell), "{cell}: {out}");
    }
    assert!(
        out.contains("F社") && out.contains("clicked") && out.contains("button"),
        "{out}"
    );
    let (code, _, err) = ras(&dir, &["run", "--event", "enter:A6=x"]);
    assert_ne!(code, 0);
    assert!(err.contains("`シート!A1` の形"), "{err}");
    let _ = std::fs::remove_dir_all(&dir);
}

/// `ras run Module.f --arg …`: a function with parameters, its arguments converted to their
/// types, what it returned and its `byref` arguments after the call.
#[test]
fn run_calls_a_function_with_arguments() {
    if !has_node() {
        return;
    }
    let src = r#"export function add(a: int, b: double, byref c: string, d?: int): double {
    c = c + "!";
    Sheet1.range("E1").value = a + b + d;
    return a + b;
}
@udf
export function twice(x: double): double { return x * 2; }
"#;
    let dir = project("run-args", &mut sales(), &[("src/calc.ras", src)]);
    let (code, out, err) = ras(&dir, &["run", "--list"]);
    assert_eq!(code, 0, "{err}");
    assert!(
        out.contains("Calc.add(a: int, b: double, byref c: string, d?: int)"),
        "{out}"
    );
    assert!(out.contains("Calc.twice(x: double)"), "{out}");
    let (code, out, err) = ras(
        &dir,
        &[
            "run", "Calc.add", "--arg", "3", "--arg", "-1.5", "--arg", "hi",
        ],
    );
    assert_eq!(code, 0, "{out}{err}");
    assert!(out.contains("戻り値: 1.5"), "{out}");
    assert!(out.contains("byref の引数: c = \"hi!\""), "{out}");
    assert!(out.contains("E1"), "{out}");
    let (code, out, _) = ras(&dir, &["run", "twice", "--arg", "4", "--json"]);
    assert_eq!(code, 0, "{out}");
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(v["result"], 8.0);
    let (code, _, err) = ras(&dir, &["run", "twice", "--arg", "abc"]);
    assert_eq!(code, 1);
    assert!(
        err.contains("実行時エラー 13") && err.contains("引数 x"),
        "{err}"
    );
    let (code, _, err) = ras(&dir, &["run", "Calc.add", "--arg", "1"]);
    assert_eq!(code, 1);
    assert!(err.contains("引数の数が違います"), "{err}");
    assert!(!err.contains("ras-runtime.js"), "{err}");
    let _ = std::fs::remove_dir_all(&dir);
}

/// `@udf` functions called from the formulas of the cells on the stand-in: those of the workbook
/// and those the program writes, with a reference as a `Range` (or its value for a parameter of
/// one value), `Application.Caller` and `Application.Volatile`.
#[test]
fn formulas_call_the_udf_functions() {
    if !has_node() {
        return;
    }
    let src = r#"@udf
export function twice(x: double): double { return x * 2; }
@udf
export function whereIs(r: Excel.Range): string { return r.address(false, false) + "@" + application.caller().address(false, false); }
@udf
export function fails(x: double): double { throw new Error("no"); }
@udf
export function readsB4(): double { application.volatile(); return Sheet1.range("B4").value; }
export function main() {
    Sheet1.range("B2").value = 4;
    debug.print("F2", Sheet1.range("F2").value);
    Sheet1.range("G2").formula = "=Twice(B3)+1";
    debug.print("G2", Sheet1.range("G2").value);
    Sheet1.range("H2").formula = "=WhereIs(A1:B2)";
    debug.print("H2", Sheet1.range("H2").value);
    Sheet1.range("I2").formula = "=IFERROR(Fails(1),\"error\")";
    debug.print("I2", Sheet1.range("I2").value);
    Sheet1.range("B3").value = 10;
    debug.print("G2", Sheet1.range("G2").value);
    Sheet1.range("J2").formula = "=ReadsB4()";
    debug.print("J2", Sheet1.range("J2").value);
    Sheet1.range("B4").value = 7;
    debug.print("J2", Sheet1.range("J2").value);
}
"#;
    let mut book = sales();
    book.set_formulas(0, at("F2"), &[vec![text("=Twice(B2)*10")]], false)
        .unwrap();
    let dir = project("udf-cells", &mut book, &[("src/calc.ras", src)]);
    let (code, out, err) = ras(&dir, &["run", "Calc.main"]);
    assert_eq!(code, 0, "{out}{err}");
    for line in [
        "F2 80",
        "G2 11",
        "H2 A1:B2@H2",
        "I2 error",
        "G2 21",
        "J2 2",
        "J2 7",
    ] {
        assert!(out.contains(line), "{line}: {out}");
    }
    let _ = std::fs::remove_dir_all(&dir);
}

/// `@udf` functions called from the formulas worked out on the side on the stand-in:
/// `Evaluate` gives their values at once (a function that evaluates too), a conditional format
/// gives its format by them (one that reads the format it decides ends), through a name too,
/// and an error raised gives none.
#[test]
fn formulas_on_the_side_call_the_udf_functions() {
    if !has_node() {
        return;
    }
    let src = r#"@udf
export function twice(x: double): double { return x * 2; }
@udf
export function isBig(r: Excel.Range): boolean { return r.value > 4; }
@udf
export function fails(x: double): double { throw new Error("no"); }
@udf
export function boldNow(r: Excel.Range): boolean { return r.displayFormat.font.bold === true; }
@udf
export function nested(x: double): double { return application.evaluate("Twice(" + x + ")") + 1; }
export function main() {
    const ws = Sheet1;
    debug.print("eval", ws.evaluate("=Twice(B2)+1"), application.evaluate("Twice(B3)*Twice(2)"));
    debug.print("nested", ws.evaluate("Nested(5)"), ws.evaluate("SUM(Twice(B2),Twice(B3))"));
    debug.print("fails", ws.evaluate("=IFERROR(Fails(1),\"error\")"), isError(ws.evaluate("Fails(1)")));
    const c = ws.range("B2:B4").formatConditions.add(xlExpression, formula1: "=IsBig(B2)");
    c.font.bold = true;
    debug.print("cf", ws.range("B2").displayFormat.font.bold, ws.range("B3").displayFormat.font.bold);
    ws.range("B2").value = 9;
    debug.print("cf again", ws.range("B2").displayFormat.font.bold);
    ThisWorkbook.names.add("Dbl", "=Twice(Sheet1!$B$4)");
    debug.print("name", ws.evaluate("Dbl+1"));
    const d = ws.range("A2").formatConditions.add(xlExpression, formula1: "=Dbl>10");
    d.font.italic = true;
    debug.print("name cf", ws.range("A2").displayFormat.font.italic);
    ws.range("B4").value = 6;
    debug.print("name cf again", ws.range("A2").displayFormat.font.italic);
    const e = ws.range("C2").formatConditions.add(xlExpression, formula1: "=Fails(B2)");
    e.font.bold = true;
    debug.print("error cf", ws.range("C2").displayFormat.font.bold);
    const f = ws.range("A3").formatConditions.add(xlExpression, formula1: "=NOT(BoldNow(A3))");
    f.font.bold = true;
    debug.print("self", ws.range("A3").displayFormat.font.bold);
}
"#;
    let dir = project("udf-side", &mut sales(), &[("src/calc.ras", src)]);
    let (code, out, err) = ras(&dir, &["run", "Calc.main"]);
    assert_eq!(code, 0, "{out}{err}");
    for line in [
        "eval 7 40",
        "nested 11 16",
        "fails error true",
        "cf false true",
        "cf again true",
        "name 5",
        "name cf false",
        "name cf again true",
        "error cf false",
        "self true",
    ] {
        assert!(out.contains(line), "{line}: {out}");
    }
    let _ = std::fs::remove_dir_all(&dir);
}

/// The run mode (`ras-main.js --serve`) runs the `@udf` functions the conditional formats and
/// the input rules of the workbook call before it answers a request (the workbook is drawn
/// then): once for the same arguments, again when a cell they are given changes.
#[test]
fn the_run_mode_settles_the_rules_that_call_udf_functions() {
    if !has_node() {
        return;
    }
    let mut book = sales();
    book.add_condition(
        0,
        at("B2:B4"),
        &serde_json::json!({ "type": "expression", "formula1": "IsBig(B2)" }),
    )
    .unwrap();
    book.add_validation(
        0,
        at("A2"),
        &serde_json::json!({ "type": "custom", "formula1": "IsName(A2)" }),
    )
    .unwrap();
    let src = r#"@udf
export function isBig(r: Excel.Range): boolean {
    debug.print("isBig", r.address(false, false), r.value);
    return r.value > 4;
}
@udf
export function isName(r: Excel.Range): boolean {
    debug.print("isName", r.value);
    return len(r.value) > 1;
}
"#;
    let dir = project("serve-udf", &mut book, &[("src/calc.ras", src)]);
    let (code, out, err) = ras(&dir, &["build", "--target", "js"]);
    assert_eq!(code, 0, "{out}{err}");
    let requests = [
        r#"{"id":1,"op":"start"}"#,
        r#"{"id":2,"op":"select","sheet":"Sheet1","range":"A6","active":"A6"}"#,
        r#"{"id":3,"op":"enter","sheet":"Sheet1","ranges":["B3"],"text":"1"}"#,
        r#"{"id":4,"op":"refresh","changes":[]}"#,
    ];
    let mut child = Command::new("node")
        .arg(dir.join("build/debug/ras-main.js"))
        .arg("--serve")
        .arg(dir.join("snap"))
        .current_dir(&dir)
        .env("RAS_BOOK_ADDON", addon())
        .env("RAS_LANG", "ja")
        .stdin(std::process::Stdio::piped())
        .stdout(std::process::Stdio::piped())
        .stderr(std::process::Stdio::piped())
        .spawn()
        .expect("node");
    {
        use std::io::Write;
        let mut stdin = child.stdin.take().unwrap();
        stdin
            .write_all(format!("{}\n", requests.join("\n")).as_bytes())
            .unwrap();
    }
    let run = child.wait_with_output().unwrap();
    assert!(
        run.status.success(),
        "{}",
        String::from_utf8_lossy(&run.stderr)
    );
    let stdout = String::from_utf8_lossy(&run.stdout).replace("\r\n", "\n");
    let mut seen = Vec::new();
    for line in stdout.lines() {
        match line.strip_prefix("\u{1e}RAS ") {
            Some(json) => {
                let reply = serde_json::from_str::<serde_json::Value>(json).unwrap();
                assert_eq!(reply["ok"], true, "{stdout}");
                assert!(reply["snapshotError"].is_null(), "{stdout}");
                if reply["id"] == 4 {
                    // (Nothing typed waited for a function: the program is told as before.)
                    assert!(reply["refreshed"].is_number() && reply["refused"].is_null());
                }
                seen.push(format!("reply {}", reply["id"]));
            }
            None if !line.starts_with("[ras]") => seen.push(line.to_string()),
            None => {}
        }
    }
    assert_eq!(
        seen,
        [
            "isBig B2 3",
            "isBig B3 5",
            "isBig B4 2",
            "isName りんご",
            "reply 1",
            "reply 2",
            "isBig B3 1",
            "reply 3",
            "reply 4",
        ],
        "{stdout}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// The controls of the sheets on the stand-in: read from the workbook, they keep their state
/// (values, linked cells, items), raise their events when it changes, and the sheet panel draws
/// them as they are (`controls.json` of the run mode, `ras book view --controls`).
#[test]
fn the_stand_in_keeps_the_state_of_the_controls() {
    if !has_node() {
        return;
    }
    let dir = project("controls", &mut sales(), &[]);
    let ops = r#"[{"op":"activeX","sheet":"Sheet1","control":"checkBox","at":"F2","name":"CheckBox1","text":"確認"},{"op":"activeX","sheet":"Sheet1","control":"textBox","at":"F4","name":"TextBox1"},{"op":"activeX","sheet":"Sheet1","control":"comboBox","at":"F6","name":"ComboBox1"},{"op":"activeX","sheet":"Sheet1","control":"spinButton","at":"F8","name":"SpinButton1"},{"op":"control","sheet":"Sheet1","control":"checkBox","at":"F10","text":"フォーム"}]"#;
    let (code, _, err) = ras(&dir, &["book", "edit", "Book.xlsx", "--op", ops]);
    assert_eq!(code, 0, "{err}");
    let (_, page, _) = ras(&dir, &["book", "view", "Book.xlsx", "--stdout"]);
    let form = view_data(&page)["sheets"][0]["objects"]
        .as_array()
        .unwrap()
        .iter()
        .find(|o| o["activex"].is_null())
        .and_then(|o| o["name"].as_str())
        .unwrap()
        .to_string();
    std::fs::create_dir_all(dir.join("objects")).unwrap();
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("objects/Sheet1.ras"),
        r#"@on("CheckBox1.Change")
function checkChanged() {
    debug.print("CheckBox1.Change", this.CheckBox1.value);
}

@on("CheckBox1.Click")
function checkClicked() {
    debug.print("CheckBox1.Click");
}

@on("ComboBox1.Change")
function comboChanged() {
    debug.print("ComboBox1.Change", this.ComboBox1.value, this.ComboBox1.listIndex);
}

@on("SpinButton1.SpinUp")
function spunUp() {
    debug.print("SpinButton1.SpinUp");
}

@on("SpinButton1.Change")
function spun() {
    debug.print("SpinButton1.Change", this.SpinButton1.value);
}
"#,
    )
    .unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        format!(
            r#"export function go() {{
    const ws = Sheet1;
    debug.print(ws.CheckBox1.value, ws.CheckBox1.caption, ws.oleObjects().count);
    ws.CheckBox1.value = true;
    ws.CheckBox1.value = true;
    ws.oleObjects("CheckBox1").linkedCell = "H1";
    debug.print("linked", ws.CheckBox1.value);
    ws.CheckBox1.value = true;
    debug.print("H1", ws.range("H1").value);
    ws.range("H1").value = false;
    debug.print("from H1", ws.CheckBox1.value);
    ws.TextBox1.text = "abc";
    debug.print("TextBox1", ws.TextBox1.value);
    ws.ComboBox1.addItem("x");
    ws.ComboBox1.addItem("y");
    ws.ComboBox1.listIndex = 1;
    debug.print("ComboBox1", ws.ComboBox1.text, ws.ComboBox1.listCount);
    ws.SpinButton1.max = 5;
    ws.SpinButton1.value = 9;
    const f = ws.shapes("{form}").controlFormat;
    f.value = xlOn;
    debug.print("form", f.value, ws.shapes("CheckBox1").name);
}}
"#
        ),
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "false 確認 4",
            // The same value again raises nothing.
            "CheckBox1.Change true",
            "CheckBox1.Click",
            // Linked to an empty cell: off; turned on, the cell is TRUE; the cell changed, the value follows.
            "linked false",
            "CheckBox1.Change true",
            "CheckBox1.Click",
            "H1 true",
            "from H1 false",
            "TextBox1 abc",
            "ComboBox1.Change y 1",
            "ComboBox1 y 2",
            // (Up to its Max.)
            "SpinButton1.Change 5",
            "form 1 CheckBox1",
        ],
        "{out}"
    );

    // The run mode: a click changes the control, raises its events, and the page draws it so.
    let mut child = Command::new("node")
        .arg(dir.join("build/debug/ras-main.js"))
        .arg("--serve")
        .arg(dir.join("snap"))
        .current_dir(&dir)
        .env("RAS_BOOK_ADDON", addon())
        .env("RAS_LANG", "ja")
        .stdin(std::process::Stdio::piped())
        .stdout(std::process::Stdio::piped())
        .stderr(std::process::Stdio::piped())
        .spawn()
        .expect("node");
    {
        use std::io::Write;
        let mut stdin = child.stdin.take().unwrap();
        let requests = [
            r#"{"id":1,"op":"start"}"#.to_string(),
            r#"{"id":2,"op":"control","sheet":"Sheet1","object":"CheckBox1","events":[{"event":"Click"}]}"#.to_string(),
            r#"{"id":3,"op":"control","sheet":"Sheet1","object":"SpinButton1","events":[{"event":"Click"}],"action":{"part":"more"}}"#.to_string(),
            r#"{"id":4,"op":"control","sheet":"Sheet1","object":"TextBox1","events":[],"text":"typed"}"#.to_string(),
            format!(r#"{{"id":5,"op":"macro","sheet":"Sheet1","object":"{form}","macro":""}}"#),
        ];
        stdin
            .write_all(format!("{}\n", requests.join("\n")).as_bytes())
            .unwrap();
    }
    let run = child.wait_with_output().unwrap();
    assert!(
        run.status.success(),
        "{}",
        String::from_utf8_lossy(&run.stderr)
    );
    let stdout = String::from_utf8_lossy(&run.stdout).replace("\r\n", "\n");
    let printed: Vec<&str> = stdout
        .lines()
        .filter(|l| !l.starts_with("[ras]") && !l.starts_with('\u{1e}'))
        .collect();
    assert_eq!(
        printed,
        [
            "CheckBox1.Change true",
            "CheckBox1.Click",
            "SpinButton1.SpinUp",
            "SpinButton1.Change 1",
        ],
        "{stdout}"
    );
    let replies: Vec<serde_json::Value> = stdout
        .lines()
        .filter_map(|l| l.strip_prefix("\u{1e}RAS "))
        .map(|j| serde_json::from_str(j).unwrap())
        .collect();
    assert!(replies.iter().all(|r| r["ok"] == true), "{stdout}");
    assert!(
        replies[1]["controlsRev"].as_i64() > replies[0]["controlsRev"].as_i64(),
        "{stdout}"
    );
    let state: serde_json::Value =
        serde_json::from_str(&std::fs::read_to_string(dir.join("snap/controls.json")).unwrap())
            .unwrap();
    let of = |name: &str| {
        state["Sheet1"]
            .as_array()
            .unwrap()
            .iter()
            .find(|c| c["name"] == name)
            .cloned()
            .unwrap()
    };
    assert_eq!(of("CheckBox1")["value"], "1");
    assert_eq!(of("SpinButton1")["position"], 1);
    assert_eq!(of("TextBox1")["value"], "typed");
    assert_eq!(of(&form)["checked"], 1);
    // The stand-in holds the values alone: what else the controls are is the workbook's.
    let keys =
        |name: &str| -> Vec<String> { of(name).as_object().unwrap().keys().cloned().collect() };
    assert_eq!(keys("CheckBox1"), ["name", "shapeId", "value"]);
    assert_eq!(keys("SpinButton1"), ["name", "position", "shapeId"]);
    assert_eq!(keys(&form), ["checked", "name", "shapeId"]);
    // (The text typed is written into the control: the objects of the sheet were edited.)
    assert_eq!(state["[edits]"][0]["sheet"], "Sheet1", "{state}");
    // Drawn as the program has them.
    let (code, page, err) = ras(
        &dir,
        &[
            "book",
            "view",
            "snap/book-0.xlsx",
            "--drawings",
            "Book.xlsx",
            "--controls",
            "snap/controls.json",
            "--stdout",
        ],
    );
    assert_eq!(code, 0, "{err}");
    let data = view_data(&page);
    let objects = data["sheets"][0]["objects"].as_array().unwrap();
    let drawn = |name: &str| objects.iter().find(|o| o["name"] == name).unwrap();
    assert_eq!(drawn("CheckBox1")["form"]["checked"], true);
    assert_eq!(drawn("TextBox1")["text"], "typed");
    assert_eq!(drawn(&form)["form"]["checked"], true);
    let _ = std::fs::remove_dir_all(&dir);
}

/// What a control is (where, its name, its text, its settings) is read of the workbook's model
/// each time, and what the program changes of it is made on the model then: the stand-in holds
/// its value alone.
#[test]
fn the_stand_in_reads_the_controls_from_the_workbook_s_model() {
    if !has_node() {
        return;
    }
    let dir = project("controls-model", &mut sales(), &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"export function go() {
    const ws = Sheet1;
    const b = ws.shapes.addFormControl(xlButtonControl, 100, 100, 72, 24);
    const top = b.top;
    const cell = b.topLeftCell.address(false, false);
    // The control moves with the cells of the workbook.
    ws.rows(1).insert();
    debug.print(cell, b.topLeftCell.address(false, false), b.top - top === ws.rows(1).height);
    b.name = "実行";
    b.textFrame.characters().text = "押す";
    b.onAction = "go";
    b.left = 30;
    const again = ws.shapes("実行");
    debug.print(again.textFrame.characters().text, again.onAction, again.left, again.width);
    const s = ws.shapes.addFormControl(xlSpinner, 200, 100, 20, 40).controlFormat;
    s.max = 5;
    s.value = 9;
    debug.print(s.value, s.max, s.min);
    const o = ws.oleObjects().add("Forms.CheckBox.1", undefined, false, false, undefined, undefined, undefined, 300, 20, 90, 30);
    o.object.caption = "確認";
    o.object.value = true;
    o.top = 60;
    debug.print(ws.oleObjects(1).object.caption, ws.oleObjects(1).object.value, o.top, o.left);
    const c = ws.shapes.addFormControl(xlCheckBox, 100, 130, 72, 24);
    const n = ws.shapes.count;
    c.delete();
    debug.print(n - ws.shapes.count);
    try {
        debug.print(c.name);
    } catch (e) {
        debug.print("deleted");
    }
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "B6 B7 true",
            "押す go 30 72",
            "5 5 0",
            "確認 true 60 300",
            "1",
            "deleted",
        ],
        "{out}"
    );
    // The workbook saved has them so.
    let (code, page, err) = ras(
        &dir,
        &[
            "book",
            "view",
            "build/debug/workbooks/Book.xlsx",
            "--stdout",
        ],
    );
    assert_eq!(code, 0, "{err}");
    let data = view_data(&page);
    let objects = data["sheets"][0]["objects"].as_array().unwrap();
    let names: Vec<&str> = objects.iter().filter_map(|o| o["name"].as_str()).collect();
    assert!(
        names.contains(&"実行") && names.contains(&"CheckBox1"),
        "{names:?}"
    );
    assert!(
        !names.iter().any(|n| n.starts_with("Check Box")),
        "{names:?}"
    );
    let drawn = |name: &str| objects.iter().find(|o| o["name"] == name).unwrap();
    assert_eq!(drawn("実行")["text"], "押す");
    assert_eq!(drawn("CheckBox1")["form"]["checked"], true);
    let _ = std::fs::remove_dir_all(&dir);
}

/// The examples of the cheat sheet are checked as they are written (docs/cheatsheet.md).
#[test]
fn cheat_sheet_examples_pass_the_check() {
    // (A checkout on Windows may have CRLF line ends.)
    let sheet = std::fs::read_to_string(
        Path::new(env!("CARGO_MANIFEST_DIR")).join("../../docs/cheatsheet.md"),
    )
    .unwrap()
    .replace("\r\n", "\n");
    let mut files: Vec<(String, String)> = Vec::new();
    for (i, block) in sheet.split("```typescript\n").skip(1).enumerate() {
        let code = block.split("```").next().unwrap().to_string();
        // `// objects/Sheet1.ras…`: the file of a sheet or of the workbook.
        let object = code
            .strip_prefix("// objects/")
            .and_then(|rest| rest.split_once(".ras"))
            .map(|(name, _)| format!("objects/{name}.ras"));
        // `// forms/frmInput.ras…`: a form's code-behind, with a design of the controls it uses.
        let form = code
            .strip_prefix("// forms/")
            .and_then(|rest| rest.split_once(".ras"))
            .map(|(name, _)| name.to_string());
        if let Some(name) = &form {
            let spec = serde_json::json!({
                "schemaVersion": 1, "kind": "ras.userform", "basis": "designer",
                "form": { "name": name, "caption": name, "width": 240, "height": 140 },
                "controls": [
                    { "id": "n", "name": "txtName", "type": "TextBox", "left": 12, "top": 12 },
                    { "id": "o", "name": "btnOK", "type": "CommandButton", "left": 12, "top": 48 },
                    { "id": "c", "name": "btnCancel", "type": "CommandButton", "left": 96, "top": 48 },
                    { "id": "p", "name": "pbWork", "type": "ProgressBar", "left": 12, "top": 80, "width": 216 },
                    { "id": "f", "name": "fpBook", "type": "FilePicker", "left": 12, "top": 110, "width": 216 }
                ]
            });
            files.push((format!("forms/{name}.form.json"), spec.to_string()));
        }
        let path = if code.starts_with("// test/") {
            format!("test/block{i}.test.ras")
        } else if let Some(name) = form {
            format!("forms/{name}.ras")
        } else {
            object.unwrap_or_else(|| format!("src/block{i}.ras"))
        };
        files.push((path, code));
    }
    assert!(files.len() >= 6, "the cheat sheet has code examples");
    let refs: Vec<(&str, &str)> = files
        .iter()
        .map(|(p, c)| (p.as_str(), c.as_str()))
        .collect();
    let dir = project("cheatsheet", &mut sales(), &refs);
    let (code, out, err) = ras(&dir, &["check"]);
    assert_eq!(code, 0, "{out}{err}");
    assert!(!err.contains("warning["), "{err}");
    // `ras cheatsheet` prints it, and `ras init` leaves the guide for AI agents.
    let (code, out, _) = ras(&dir, &["cheatsheet"]);
    assert_eq!(code, 0);
    assert!(
        out.starts_with("# RAS 早見表"),
        "{}",
        &out[..40.min(out.len())]
    );
    let fresh = temp_dir("init-agents");
    let (code, _, err) = ras(&fresh, &["init", "."]);
    assert_eq!(code, 0, "{err}");
    assert!(std::fs::read_to_string(fresh.join("AGENTS.md"))
        .unwrap()
        .contains("ras book dump"));
    let _ = std::fs::remove_dir_all(&dir);
    let _ = std::fs::remove_dir_all(&fresh);
}

/// `ras sheet`: the sheets of the workbook file and their files in `objects/` change together
/// (spec §14.16). The workbook is read back as Excel's stand-in reads it.
#[test]
fn sheets_are_added_copied_renamed_and_removed() {
    use ras_workbook::book::Read;
    let mut book = sales();
    book.add_sheet(1, Some("Data")).unwrap();
    book.set_values(
        1,
        at("A1:A3"),
        &[
            vec![Val::Num(1.0)],
            vec![Val::Num(2.0)],
            vec![Val::Num(3.0)],
        ],
    )
    .unwrap();
    book.set_formulas(0, at("E1"), &[vec![text("=SUM(Data!A1:A3)")]], false)
        .unwrap();
    book.add_name("データ", None, "Data!$A$1:$A$3").unwrap();
    let main = "export function total(): double {\n    return Sheet2.range(\"A1\").value as double + Sheet1.range(\"E1\").value as double;\n}\n";
    let dir = project(
        "sheets",
        &mut book,
        &[
            ("src/main.ras", main),
            (
                "objects/Sheet2.ras",
                "export function first(): any {\n    return this.range(\"A1\").value;\n}\n",
            ),
        ],
    );
    let book_file = dir.join("Book.xlsx");
    let names = || {
        let b = Book::open(&book_file).unwrap();
        (0..b.sheet_count())
            .map(|i| {
                format!(
                    "{}={}",
                    b.sheet_name(i).unwrap_or_default(),
                    b.code_name(i).unwrap_or_default()
                )
            })
            .collect::<Vec<_>>()
    };
    let formula = |cell: &str| match &Book::open(&book_file)
        .unwrap()
        .get(0, at(cell), Read::Formula)
        .unwrap()[0][0]
    {
        Val::Text(t) => t.clone(),
        other => format!("{other:?}"),
    };
    assert_eq!(names(), ["Sheet1=Sheet1", "Data=Sheet2"]);

    let (code, out, err) = ras(&dir, &["sheet", "list"]);
    assert_eq!(code, 0, "{err}");
    assert!(
        out.contains("Sheet1（コード名 Sheet1）")
            && out.contains("Data（コード名 Sheet2）  objects/Sheet2.ras")
            && out.contains("ファイルなし"),
        "{out}"
    );

    // Add: the sheet and its file.
    let (code, out, err) = ras(&dir, &["sheet", "add", "集計", "--after", "Sheet1"]);
    assert_eq!(code, 0, "{out}{err}");
    assert!(
        out.contains("シート「集計」（コード名 Sheet3）を追加しました")
            && out.contains("作成: objects/Sheet3.ras"),
        "{out}"
    );
    assert_eq!(names(), ["Sheet1=Sheet1", "集計=Sheet3", "Data=Sheet2"]);
    assert!(std::fs::read_to_string(dir.join("objects/Sheet3.ras"))
        .unwrap()
        .contains("シート「集計」（コード名 Sheet3）"));
    assert_eq!(formula("E1"), "=SUM(Data!A1:A3)");
    let (code, _, err) = ras(&dir, &["check"]);
    assert_eq!(code, 0, "{err}");

    // Rename: the tab name in the formulas, the code name in the sources and the file name.
    let (code, out, err) = ras(
        &dir,
        &[
            "sheet",
            "rename",
            "Data",
            "--name",
            "売上 2026",
            "--code-name",
            "Sales",
            "--json",
        ],
    );
    assert_eq!(code, 0, "{out}{err}");
    let result: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(result["codeName"], "Sales");
    assert_eq!(result["before"]["codeName"], "Sheet2");
    assert_eq!(result["renamed"][0]["to"], "objects/Sales.ras");
    assert_eq!(result["references"], 1);
    assert!(result["formulas"].as_u64().unwrap() >= 2, "{result}");
    assert_eq!(names(), ["Sheet1=Sheet1", "集計=Sheet3", "売上 2026=Sales"]);
    assert_eq!(formula("E1"), "=SUM('売上 2026'!A1:A3)");
    assert!(
        Book::open(&book_file)
            .unwrap()
            .names()
            .iter()
            .any(|(name, _, refers)| name == "データ" && refers.contains("売上 2026")),
        "{:?}",
        Book::open(&book_file).unwrap().names()
    );
    assert!(std::fs::read_to_string(dir.join("src/main.ras"))
        .unwrap()
        .contains("Sales.range(\"A1\")"));
    assert!(dir.join("objects/Sales.ras").is_file() && !dir.join("objects/Sheet2.ras").exists());
    let (code, _, err) = ras(&dir, &["check"]);
    assert_eq!(code, 0, "{err}");
    // The value the formula computes is still there for the stand-in.
    let (code, out, err) = ras(&dir, &["run", "Main.total"]);
    assert_eq!(code, 0, "{out}{err}");

    // Copy: the cells and the file.
    let (code, out, err) = ras(&dir, &["sheet", "copy", "Sales"]);
    assert_eq!(code, 0, "{out}{err}");
    assert_eq!(
        names(),
        [
            "Sheet1=Sheet1",
            "集計=Sheet3",
            "売上 2026=Sales",
            "売上 2026 (2)=Sheet2"
        ]
    );
    assert_eq!(
        std::fs::read_to_string(dir.join("objects/Sheet2.ras")).unwrap(),
        std::fs::read_to_string(dir.join("objects/Sales.ras")).unwrap()
    );
    assert_eq!(
        Book::open(&book_file)
            .unwrap()
            .get(3, at("A1:A3"), Read::Value)
            .unwrap(),
        vec![
            vec![Val::Num(1.0)],
            vec![Val::Num(2.0)],
            vec![Val::Num(3.0)]
        ]
    );

    // Remove: refused while something refers to the sheet.
    let (code, out, err) = ras(&dir, &["sheet", "remove", "Sales"]);
    assert_eq!(code, 1, "{out}{err}");
    assert!(
        err.contains("objects/Sales.ras にコードがあります")
            && err.contains("src/main.ras:2")
            && err.contains("Sheet1!E1")
            && err.contains("名前の定義 データ")
            && err.contains("--force"),
        "{err}"
    );
    assert_eq!(names().len(), 4);
    assert!(dir.join("objects/Sales.ras").is_file());
    let (code, out, err) = ras(&dir, &["sheet", "remove", "Sales", "--force", "--json"]);
    assert_eq!(code, 0, "{out}{err}");
    assert_eq!(
        names(),
        ["Sheet1=Sheet1", "集計=Sheet3", "売上 2026 (2)=Sheet2"]
    );
    assert!(!dir.join("objects/Sales.ras").exists());
    // The formula and the defined name that referred to the sheet were rewritten to `#REF!`
    // (as Excel does; the stand-in cannot read such a formula back).
    let result: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(
        (result["removed"][0].as_str(), result["formulas"].as_u64()),
        (Some("objects/Sales.ras"), Some(2)),
        "{result}"
    );
    assert!(!formula("E1").contains("売上"), "{}", formula("E1"));
    // A sheet without code that nothing refers to goes without `--force`.
    let (code, out, err) = ras(&dir, &["sheet", "remove", "集計"]);
    assert_eq!(code, 0, "{out}{err}");
    assert!(!dir.join("objects/Sheet3.ras").exists());

    // What cannot be done says why, and changes nothing.
    for (args, why) in [
        (&["sheet", "add", "Sheet1"][..], "既にあります"),
        (&["sheet", "add", "a/b"][..], "見出しの名前にできません"),
        (
            &["sheet", "add", "New", "--code-name", "main"][..],
            "ほかのシートかモジュールが使っています",
        ),
        (
            &["sheet", "rename", "Nope", "--name", "x"][..],
            "というシートがありません",
        ),
        (
            &["sheet", "rename", "Sheet1"][..],
            "新しい名前を指定してください",
        ),
    ] {
        let (code, out, err) = ras(&dir, args);
        assert!(code != 0 && err.contains(why), "{args:?}: {out}{err}");
    }
    assert_eq!(names(), ["Sheet1=Sheet1", "売上 2026 (2)=Sheet2"]);
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn book_edit_writes_the_cells_into_the_file() {
    use ras_workbook::book::Read;
    let mut book = sales();
    let dir = project("edit", &mut book, &[("src/main.ras", REPORT)]);
    let file = dir.join("Book.xlsx");
    let cells = |range: &str, what: Read| -> Vec<Vec<Val>> {
        Book::open(&file).unwrap().get(0, at(range), what).unwrap()
    };

    // The project's workbook: cells typed into, the formulas that read them calculated.
    let (code, out, err) = ras(
        &dir,
        &["book", "edit", "--set", "B2=10", "--set", "D2==C2/2"],
    );
    assert_eq!(code, 0, "{out}{err}");
    assert!(out.contains("Book.xlsx を書き換えました"), "{out}");
    assert_eq!(
        cells("B2:D2", Read::Value),
        [[Val::Num(10.0), Val::Num(1000.0), Val::Num(500.0)]]
    );
    assert_eq!(cells("C5", Read::Value), [[Val::Num(1700.0)]]);
    // The file as it was is kept in build/backup/.
    let kept = std::fs::read_dir(dir.join("build/backup")).unwrap().count();
    assert_eq!(kept, 1);

    // Rows inserted and deleted, cells cleared; edits as JSON, from the standard input too.
    let (code, out, err) = ras(
        &dir,
        &[
            "book",
            "edit",
            "Book.xlsx",
            "--insert",
            "3:3",
            "--clear",
            "D2",
        ],
    );
    assert_eq!(code, 0, "{out}{err}");
    assert_eq!(
        cells("A2:C4", Read::Formula),
        [
            [text("りんご"), text("10"), text("=B2*100")],
            [text(""), text(""), text("")],
            [text("みかん"), text("5"), text("=B4*100")],
        ]
    );
    assert_eq!(cells("C6", Read::Formula), [[text("=SUM(C2:C5)")]]);
    let (code, out, err) = ras(
        &dir,
        &[
            "book",
            "edit",
            "--sheet",
            "Sheet1",
            "--op",
            r#"[{"op":"delete","range":"3:3"},{"op":"copy","from":"A2:C2","to":"A8"}]"#,
        ],
    );
    assert_eq!(code, 0, "{out}{err}");
    assert_eq!(
        cells("A8:C8", Read::Formula),
        [[text("りんご"), text("10"), text("=B8*100")]]
    );
    assert_eq!(
        Book::open(&file).unwrap().names()[0].2,
        "Sheet1!$C$5",
        "the name is where it was again"
    );

    // --view: the page of the workbook as it is now, for the editor's panel.
    let (code, out, err) = ras(
        &dir,
        &["book", "edit", "--set", "A9=x", "--view", "--editable"],
    );
    assert_eq!(code, 0, "{err}");
    let data = view_data(&out);
    assert_eq!(data["editable"], true);
    assert!(
        data["sheets"][0]["cells"]
            .as_array()
            .unwrap()
            .iter()
            .any(|c| c["r"] == 8 && c["c"] == 0 && c["t"] == "x"),
        "{}",
        data["sheets"][0]["cells"]
    );
    // (`ras book view` makes a page that is only read, unless asked.)
    let (_, out, _) = ras(&dir, &["book", "view", "--stdout"]);
    assert!(view_data(&out).get("editable").is_none());

    // Formats, sizes and the filter, and what the page of the grid is told of them.
    let (code, out, err) = ras(
        &dir,
        &[
            "book",
            "edit",
            "--view",
            "--op",
            r##"[{"op":"format","range":"A1:C1","set":{"bold":true,"fill":"#DDEEFF"}},{"op":"size","range":"A:A","px":160},{"op":"filter","range":"A1"},{"op":"filterBy","column":"A","values":["りんご"]}]"##,
        ],
    );
    assert_eq!(code, 0, "{out}{err}");
    let sheet = &view_data(&out)["sheets"][0];
    assert_eq!(sheet["colWidths"][0], 160.0);
    assert_eq!(sheet["filter"], "A1:C5");
    assert_eq!(
        sheet["filterColumns"]["0"],
        serde_json::json!({ "values": ["りんご"], "blanks": false })
    );
    // (みかん and ぶどう are hidden.)
    assert_eq!(sheet["rowHeights"][2], 0.0);
    let mut edited = Book::open(&file).unwrap();
    assert_eq!(
        edited.format_of(0, at("A1:C1"), "font.bold").unwrap(),
        Some(Val::Bool(true))
    );
    assert_eq!(edited.hidden(0, false, 2, 3), Some(true));
    let (code, out, err) = ras(
        &dir,
        &["book", "edit", "--op", r#"{"op":"filter","off":true}"#],
    );
    assert_eq!(code, 0, "{out}{err}");
    assert_eq!(
        Book::open(&file).unwrap().hidden(0, false, 2, 3),
        Some(false)
    );

    // -o: another file; the workbook stays.
    let before = std::fs::read(&file).unwrap();
    let (code, out, err) = ras(
        &dir,
        &["book", "edit", "--set", "A1=見出し", "-o", "build/out.xlsx"],
    );
    assert_eq!(code, 0, "{out}{err}");
    assert_eq!(std::fs::read(&file).unwrap(), before);
    assert_eq!(
        Book::open(&dir.join("build/out.xlsx"))
            .unwrap()
            .get(0, at("A1"), Read::Value)
            .unwrap(),
        [[text("見出し")]]
    );

    // What cannot be done says why (exit code 1), and the file is not written.
    for (args, why) in [
        (&["book", "edit"][..], "編集が指定されていません"),
        (&["book", "edit", "--set", "B2"][..], "`=` で区切って"),
        (
            &["book", "edit", "--sheet", "Nope", "--set", "A1=x"][..],
            "シート `Nope` がありません",
        ),
        (
            &["book", "edit", "--op", "{\"op\":\"x\"}"][..],
            "編集 `x` はありません",
        ),
    ] {
        let (code, out, err) = ras(&dir, args);
        assert!(code != 0 && err.contains(why), "{args:?}: {out}{err}");
    }
    // A workbook open in Excel (its owner file is there) is not written to.
    std::fs::write(dir.join("~$Book.xlsx"), "").unwrap();
    let (code, _, err) = ras(&dir, &["book", "edit", "--set", "A1=x"]);
    assert!(code == 1 && err.contains("Excel で開かれている"), "{err}");
    assert_eq!(std::fs::read(&file).unwrap(), before);
    let _ = std::fs::remove_dir_all(&dir);
}

/// `application.fileDialog(…)` of the stand-in for Excel is answered as `getOpenFilename` is
/// (spec §14.11.14): by a test's `mockGetOpenFilename`, with several paths or a cancel.
#[test]
fn the_stand_in_answers_file_dialogs_like_get_open_filename() {
    if !has_node() {
        return;
    }
    const SRC: &str = r#"export function pick(): string[] {
    const fd = application.fileDialog(Office.MsoFileDialogType.msoFileDialogFilePicker);
    fd.allowMultiSelect = true;
    fd.filters.clear();
    fd.filters.add("Excel", "*.xlsx");
    const out: string[] = [];
    if (fd.show() != -1) return out;
    for (let i = 1; i <= fd.selectedItems.count; i++) {
        out.push(fd.selectedItems.item(i));
    }
    return out;
}
"#;
    const TEST: &str = r#"import { pick } from "../src/pick";

describe("FileDialog", () => {
    test("選んだファイル", () => {
        const m = mockGetOpenFilename(() => ["C:\\a.xlsx", "C:\\b.xlsx"]);
        expect(pick()).toEqual(["C:\\a.xlsx", "C:\\b.xlsx"]);
        expect(m.calls.length).toBe(1);
    });
    test("キャンセル", () => {
        mockGetOpenFilename(() => false);
        expect(pick()).toHaveLength(0);
    });
});
"#;
    let dir = project(
        "filedialog",
        &mut sales(),
        &[("src/pick.ras", SRC), ("test/pick.test.ras", TEST)],
    );
    let (code, out, err) = ras(&dir, &["test"]);
    assert_eq!(code, 0, "{out}{err}");
    let _ = std::fs::remove_dir_all(&dir);
}

const RANGE_ARRAYS: &str = r#"export function ranges() {
    const ws = Sheet1;
    let n = 0;
    for (let r = 1; r <= 3; r++) {
        for (let c = 1; c <= 2; c++) {
            n++;
            ws.range("J1").offset(r - 1, c - 1).value = n;
        }
    }
    // The values of several cells: a 1-based array of 2 dimensions, as in VBA.
    let v: any = Excel.errorToNull(ws.range("J1:K3").value);
    let s = `${lBound(v)} ${uBound(v)} ${lBound(v, 2)} ${uBound(v, 2)} ${v[3, 1]} ${v[1, 2]}|`;
    for (const x of v) s += x;
    v[1, 1] = 9;
    const w = v;
    w[1, 1] = 10;
    s += `|${v[1, 1]}`;
    // An array made by `redim` is written to a range: 2 dimensions are rows and columns, 1 is a row.
    let out: any;
    redim(out, 1, 2, 1, 2);
    out[1, 1] = "p"; out[1, 2] = "q"; out[2, 1] = "r"; out[2, 2] = "s";
    ws.range("M1:N2").value = out;
    let row: any;
    redim(row, 0, 1);
    row[0] = "x"; row[1] = "y";
    ws.range("M4:N4").value = row;
    s += `|${ws.range("N1").value}${ws.range("M2").value}${ws.range("N4").value}`;
    redimPreserve(v, 1, 3, 1, 3);
    s += `|${uBound(v, 2)} ${v[3, 2]} ${v[1, 3] == null}`;
    // `toArray()` stays the 0-based RAS array.
    const t = ws.range("J1:K3").toArray();
    const a: any = Excel.errorToNull(t);
    s += `|${t[2][0]} ${a[2, 0]} ${lBound(a)}`;
    debug.print(s);
    try {
        debug.print(v[1]);
    } catch (e) {
        debug.print("one subscript", e.code);
    }
}
"#;

/// The `value` of several cells is a 1-based array of 2 dimensions for `v[i, j]`, `lBound` /
/// `uBound`, `for...of` and `redimPreserve`, and arrays made by `redim` are written to ranges
/// (spec §4.6). The expected output is what the VBA build prints in Excel.
#[test]
fn run_range_values_are_vba_arrays() {
    if !has_node() {
        return;
    }
    let dir = project("arrays", &mut sales(), &[("src/arr.ras", RANGE_ARRAYS)]);
    let (code, out, err) = ras(&dir, &["run", "Arr.ranges"]);
    assert_eq!(code, 0, "{out}{err}");
    assert!(
        out.contains("1 3 1 2 5 2|135246|9|qry|3 6 true|5 5 0\n"),
        "{out}"
    );
    assert!(out.contains("one subscript 9\n"), "{out}");
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn book_samples_makes_the_workbooks_of_a_recipe() {
    use ras_workbook::book::Read;
    let mut book = sales();
    let master = book.add_sheet(1, Some("マスタ")).unwrap();
    book.set_values(master, at("A1"), &[vec![Val::Num(5.0)]])
        .unwrap();
    book.set_formulas(
        0,
        at("E1:E2"),
        &[
            vec![text("=マスタ!A1*2")],
            vec![text("=IFERROR(SUM(マスタ!$A$1:$B$2),\"\")")],
        ],
        false,
    )
    .unwrap();
    let dir = project("samples", &mut book, &[]);
    std::fs::create_dir_all(dir.join("test/fixtures")).unwrap();
    std::fs::copy(dir.join("Book.xlsx"), dir.join("test/fixtures/Source.xlsx")).unwrap();
    let recipe = dir.join("test/fixtures/samples.json");
    std::fs::write(
        &recipe,
        r#"{
  "source": "Source.xlsx",
  "samples": [
    { "output": "Typed.xlsx", "edits": [
      { "sheet": "Sheet1", "set": { "B2": "7a", "B3": "7 a" } },
      { "sheet": "Sheet1", "clear": ["A4"] },
      { "op": "name", "name": "Print_Area", "scope": "Sheet1", "ref": "Sheet1!$A$1:$C$3" }
    ] },
    { "output": "NoMaster.xlsx", "edits": [ { "op": "sheet", "action": "remove", "sheet": "マスタ" } ] }
  ]
}"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["book", "samples", "test/fixtures/samples.json"]);
    assert_eq!(code, 0, "{out}{err}");
    let mut typed = Book::open(&dir.join("test/fixtures/Typed.xlsx")).unwrap();
    // `7a` stays text, as Excel reads it; `7 a` is a time.
    assert_eq!(
        typed.get(0, at("B2:B3"), Read::Value2).unwrap(),
        [[text("7a")], [Val::Num(7.0 / 24.0)]]
    );
    assert_eq!(typed.get(0, at("A4"), Read::Value).unwrap(), [[Val::Empty]]);
    // `Print_Area` of a sheet is Excel's own print area.
    assert_eq!(typed.print_area(0), "$A$1:$C$3");
    // A removed sheet: the whole reference becomes #REF! and the formulas are calculated again.
    let mut gone = Book::open(&dir.join("test/fixtures/NoMaster.xlsx")).unwrap();
    assert_eq!(gone.sheet_count(), 1);
    assert_eq!(
        gone.get(0, at("E1:E2"), Read::Formula).unwrap(),
        [[text("=#REF!*2")], [text("=IFERROR(SUM(#REF!),\"\")")]]
    );
    assert_eq!(
        gone.get(0, at("E1:E2"), Read::Value).unwrap(),
        [[Val::Err(2023)], [text("")]]
    );
    // --check: the files are as the recipe makes them, until one is changed.
    let (code, out, _) = ras(
        &dir,
        &["book", "samples", "test/fixtures/samples.json", "--check"],
    );
    assert_eq!(code, 0, "{out}");
    std::fs::copy(dir.join("Book.xlsx"), dir.join("test/fixtures/Typed.xlsx")).unwrap();
    let (code, out, _) = ras(
        &dir,
        &["book", "samples", "test/fixtures/samples.json", "--check"],
    );
    assert_eq!(code, 1, "{out}");
    assert!(out.contains("Typed.xlsx: レシピと違います"), "{out}");
    let _ = std::fs::remove_dir_all(&dir);
}

/// `ras doc`: a member of the type definitions with its VBA name and stand-in support, the
/// members of a type, and the similar names of a name it does not have (spec §14.15).
#[test]
fn doc_looks_up_the_api() {
    let dir = temp_dir("doc");
    let (code, out, err) = ras(&dir, &["doc", "Range.find"]);
    assert_eq!(code, 0, "{err}");
    assert!(out.starts_with("Excel.Range.find\n"), "{out}");
    assert!(out.contains("VBA: Range.Find"), "{out}");
    assert!(
        out.contains(
            "Excel 互換レイヤー（ras run・ras test・Excel を使わないデバッグ実行）: 使える"
        ),
        "{out}"
    );
    assert!(out.contains("条件に一致する最初のセルを返す"), "{out}");

    let (_, out, _) = ras(&dir, &["doc", "range.removesubtotal"]);
    assert!(out.contains("無い（実行時エラー 438）"), "{out}");

    let (code, out, _) = ras(&dir, &["doc", "--list", "Excel.Shape"]);
    assert_eq!(code, 0);
    assert!(
        out.lines().any(|l| l.starts_with("delete(): void")),
        "{out}"
    );
    assert!(
        out.lines()
            .any(|l| l.starts_with("duplicate(): Excel.Shape")
                && l.ends_with("［互換レイヤーに無い］")),
        "{out}"
    );

    let (_, out, _) = ras(&dir, &["doc", "msgBox", "--json"]);
    let v: serde_json::Value = serde_json::from_str(out.trim()).unwrap();
    assert_eq!(v["vba"], "MsgBox");
    assert_eq!(v["kind"], "function");
    assert_eq!(v["standIn"], "available");

    let (code, _, err) = ras(&dir, &["doc", "Range.fnd"]);
    assert_ne!(code, 0);
    assert!(
        err.contains("似た名前: ") && err.contains("Excel.Range.find"),
        "{err}"
    );
}

/// Differences from Excel the stand-in no longer has (measured with Excel 2021): `strConv`
/// through code page 932, VBA's date patterns of `format`, the notes' boxes in `Shapes`, and
/// `DisplayFormat` with the conditional formats.
#[test]
fn the_stand_in_matches_excel_in_texts_shapes_and_shown_formats() {
    if !has_node() {
        return;
    }
    let dir = project("standin-30", &mut sales(), &[]);
    let ops = r##"[{"op":"note","sheet":"Sheet1","at":"E1","text":"前からある","author":"RAS"},
        {"op":"conditional","sheet":"Sheet1","range":"B2:B4","type":"cellIs","operator":"greaterThan","values":[4],
         "format":{"color":"#FF0000","fill":"#FFFF00","bold":true}}]"##;
    let (code, _, err) = ras(&dir, &["book", "edit", "Book.xlsx", "--op", ops]);
    assert_eq!(code, 0, "{err}");
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"export function go() {
    const s = "写真No.2〜3 é€ｱ";
    debug.print(strConv(s, vbNarrow), strConv(s, vbWide), strConv(s, vbUpperCase), strConv(s, 0));
    const d = dateSerial(2026, 1, 2) + timeSerial(15, 4, 5);
    debug.print(format(d, "yyyymmdd_hhnnss"), format(d, "hh:mm"), format(d, "mm:ss"));
    const ws = Sheet1;
    ws.range("B3").addComment("多い");
    let names = "";
    for (const sh of ws.shapes) names += `${sh.name}:${sh.type} `;
    debug.print(names.trim(), ws.range("B3").comment.shape.name);
    debug.print(ws.shapes("Comment 1").topLeftCell.address());
    ws.range("E1").comment.visible = true;
    debug.print(ws.shapes("Comment 1").topLeftCell.address(false, false), ws.shapes("Comment 1").visible);
    for (const a of ["B2", "B3"]) {
        const f = ws.range(a).displayFormat;
        debug.print(a, f.font.color, f.interior.color, f.font.bold, f.interior.pattern, ws.range(a).font.bold);
    }
    debug.print(ws.range("B2:B3").displayFormat.font.bold === null);
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            // A character code page 932 lacks is "?" with any conversion; a Latin letter with a
            // mark is the letter.
            "写真No.2?3 e?ｱ 写真Ｎｏ．２？３　ｅ？ア 写真NO.2?3 E?ｱ 写真No.2〜3 é€ｱ",
            // `m` after an hour is the minute; before a second it stays the month.
            "20260102_150405 15:04 01:05",
            // Named by their VML shape ids: the note of the file first, then the new one.
            "Comment 1:4 Comment 2:4 Comment 2",
            // A hidden note's box is where the file puts it, as Excel reads it.
            "$F$1",
            "F1 -1",
            // B3 (5) is over 4: red, yellow, bold, solid; B2 (3) is as it is.
            "B2 0 16777215 false -4142 false",
            "B3 255 65535 true 1 false",
            "true",
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// Tables, input rules and conditional formats of the stand-in (`ListObjects`,
/// `Range.Validation`, `Range.FormatConditions`), as Excel 2021 reads and changes them.
#[test]
fn the_stand_in_reads_and_changes_tables_input_rules_and_conditional_formats() {
    if !has_node() {
        return;
    }
    let dir = project("standin-35", &mut sales(), &[]);
    let ops = r##"[{"op":"table","sheet":"Sheet1","range":"A1:C4","name":"売上"},
        {"op":"validation","sheet":"Sheet1","range":"B2:B4","type":"whole","operator":"between","formula1":"0","formula2":"10"},
        {"op":"conditional","sheet":"Sheet1","range":"C2:C4","type":"cellIs","operator":"lessThan","values":[300],"format":{"bold":true}}]"##;
    let (code, _, err) = ras(&dir, &["book", "edit", "Book.xlsx", "--op", ops]);
    assert_eq!(code, 0, "{err}");
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"export function go() {
    const ws = Sheet1;
    const t = ws.listObjects.item(1);
    debug.print(t.name, t.range.address(), t.dataBodyRange.address(), t.listRows.count, t.listColumns.item("金額").dataBodyRange.address(), ws.range("B3").listObject.name, ws.range("E1").listObject === null);
    const v = ws.range("B3").validation;
    debug.print(v.type, v.operator, v.formula1, v.formula2, v.alertStyle, v.ignoreBlank);
    try {
        debug.print(ws.range("E1").validation.type);
    } catch (e) {
        debug.print("none", e.code);
    }
    const w = ws.range("E2:E5").validation;
    w.add(xlValidateList, xlValidAlertStop, xlBetween, "甲,乙");
    w.inputMessage = "選ぶ";
    try {
        w.add(xlValidateWholeNumber, xlValidAlertStop, xlBetween, 1, 2);
    } catch (e) {
        debug.print("again", e.code);
    }
    ws.range("E3").validation.delete();
    debug.print(ws.range("E4").validation.formula1, ws.range("E5").validation.inputMessage, ws.range("E2").validation.type);
    ws.range("F2").validation.add(xlValidateWholeNumber, xlValidAlertWarning, xlGreater, "=B2");
    debug.print(ws.range("F2").validation.formula1, ws.range("F2").validation.alertStyle);
    const fc = ws.range("C2:C4").formatConditions;
    debug.print(fc.count, fc.item(1).type, fc.item(1).operator, fc.item(1).formula1, fc.item(1).appliesTo.address());
    const c = ws.range("B2:B4").formatConditions.add(xlCellValue, xlGreater, "=4");
    c.interior.color = rgb(255, 0, 0);
    debug.print(c.priority, c.formula1, ws.range("B3").displayFormat.interior.color, ws.range("B2").displayFormat.interior.color);
    ws.range("C2:C3").formatConditions.delete();
    debug.print(ws.range("C2").formatConditions.count, ws.range("C4").formatConditions.item(1).appliesTo.address());
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "売上 $A$1:$C$4 $A$2:$C$4 3 $C$2:$C$4 売上 true",
            "1 1 0 10 1 true",
            // A cell without a rule: error 1004, as in Excel.
            "none 1004",
            "again 1004",
            // The items of a list as given; a reference with `=`.
            "甲,乙 選ぶ 3",
            "=B2 2",
            // The formulas of a conditional format always with `=`.
            "1 1 6 =300 $C$2:$C$4",
            "2 =4 255 16777215",
            "0 $C$4",
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// Pivot tables of the stand-in (`PivotCaches`, `PivotTables`, `PivotTable`, `PivotField`,
/// `PivotItem`): made, changed, refreshed and deleted on the model of pivot tables of the
/// workbook, laid out as Japanese Excel 2021 lays them out.
#[test]
fn the_stand_in_makes_and_changes_pivot_tables() {
    if !has_node() {
        return;
    }
    let mut b = Book::new_book();
    b.set_values(
        0,
        at("A1:C6"),
        &[
            vec![text("地域"), text("商品"), text("数量")],
            vec![text("東"), text("りんご"), Val::Num(3.0)],
            vec![text("西"), text("みかん"), Val::Num(5.0)],
            vec![text("東"), text("みかん"), Val::Num(2.0)],
            vec![text("西"), text("りんご"), Val::Num(4.0)],
            vec![text("東"), text("ぶどう"), Val::Num(1.0)],
        ],
    )
    .unwrap();
    let dir = project("standin-pivot", &mut b, &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r##"function cells(ws: Excel.Worksheet, a: Excel.Range): string {
    const out: string[] = [];
    for (const row of a.rows) {
        let line = "";
        for (const c of row.cells) line += `${c.text}|`;
        out.push(line);
    }
    return out.join(" ");
}

export function go() {
    const ws = Sheet1;
    const pc = ws.parent.pivotCaches().create(xlDatabase, ws.range("A1:C6"));
    const pt = pc.createPivotTable(ws.range("F3"), "集計");
    pt.pivotFields("地域").orientation = xlRowField;
    pt.pivotFields("商品").orientation = xlColumnField;
    const df = pt.addDataField(pt.pivotFields("数量"), "数量計", xlSum);
    debug.print(pt.name, pt.tableRange1.address(false, false), pt.sourceData, ws.pivotTables().count, ws.range("G5").pivotTable.name, df.name, df.function, pt.dataBodyRange.address(false, false));
    debug.print(cells(ws, pt.tableRange2));
    pt.pivotFields("商品").pivotItems("ぶどう").visible = false;
    df.function = xlCount;
    df.caption = "件数";
    debug.print(cells(ws, pt.tableRange2), pt.pivotFields("商品").hiddenItems().count);
    pt.pivotFields("商品").orientation = xlPageField;
    pt.pivotFields("商品").currentPage = "りんご";
    debug.print(pt.pageFields().count, pt.pivotFields("商品").currentPage, pt.tableRange1.address(false, false), pt.tableRange2.address(false, false));
    debug.print(cells(ws, pt.tableRange2));
    ws.range("C2").value = 30;
    df.function = xlSum;
    debug.print(ws.range("G5").text, df.name);
    pt.refreshTable();
    pt.rowAxisLayout(xlTabularRow);
    pt.columnGrand = false;
    df.numberFormat = "#,##0";
    debug.print(cells(ws, pt.tableRange2), df.name, df.numberFormat);
    pt.addFields("商品", null, null, false);
    debug.print(pt.rowFields(1).name, pt.pageFields().count, pt.pivotFields("地域").orientation, pt.dataFields(1).name, pt.pivotCache().sourceData, ws.parent.pivotCaches().count);
    try {
        ws.range("F5").clearContents();
    } catch (e) {
        debug.print("part", e.code);
    }
    pt.tableRange2.clear();
    debug.print(ws.pivotTables().count);
    try {
        debug.print(ws.range("F5").pivotTable.name);
    } catch (e) {
        debug.print("none", e.code);
    }
}
"##,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            // Japanese Excel sorts kanji by their codes (西 90BC, 東 938C), kana as in the
            // syllabary.
            "集計 F3:J7 Sheet1!R1C1:R6C3 1 集計 数量計 -4157 G5:J7",
            "数量計|列ラベル|||| 行ラベル|ぶどう|みかん|りんご|総計| 西||5|4|9| 東|1|2|3|6| 総計|1|7|7|15|",
            "件数|列ラベル||| 行ラベル|みかん|りんご|総計| 西|1|1|2| 東|1|1|2| 総計|2|2|4| 1",
            // The filter goes above the table, which stays where it is.
            "1 りんご F3:G6 F1:G6",
            "商品|りんご| || 行ラベル|件数| 西|1| 東|1| 総計|2|",
            // What the table shows changes when it is refreshed; a name given stays.
            "3 件数",
            "商品|りんご| || 地域|件数| 西|4| 東|30| 件数 #,##0",
        ]
        .into_iter()
        .chain([
            "商品 0 0 件数 Sheet1!R1C1:R6C3 1",
            // Part of a pivot table cannot be cleared; all of it deletes it.
            "part 1004",
            "0",
            "none 1004",
        ])
        .collect::<Vec<_>>(),
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// Objects the program adds on the stand-in (`Shapes.AddShape`, `AddTextbox`, `AddLine`,
/// `AddFormControl`, `OLEObjects.Add`), turned and put in front or behind: named, numbered and
/// placed as Excel 2021 does it.
#[test]
fn the_stand_in_adds_shapes_and_controls_as_excel_does() {
    if !has_node() {
        return;
    }
    let dir = project("standin-34", &mut sales(), &[]);
    let ops = r##"[{"op":"shape","sheet":"Sheet1","shape":"rect","at":"E2","text":"前から"}]"##;
    let (code, _, err) = ras(&dir, &["book", "edit", "Book.xlsx", "--op", ops]);
    assert_eq!(code, 0, "{err}");
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"function d(s: Excel.Shape): string {
    return `${s.name} ${s.type} ${s.left},${s.top},${s.width},${s.height} ${s.topLeftCell.address(false, false)} ${s.placement}`;
}

export function go() {
    const ws = Sheet1;
    const r = ws.shapes.addShape(msoShapeRoundedRectangle, 10, 20, 100, 50);
    r.textFrame.characters().text = "新しい";
    debug.print(d(r), r.autoShapeType, r.textFrame2.textRange.text);
    debug.print(d(ws.shapes.addShape(109, 30, 40, 60, 60)));
    debug.print(d(ws.shapes.addTextbox(msoTextOrientationHorizontal, 50, 60, 80, 30)));
    const l = ws.shapes.addLine(200, 10, 100, 60);
    debug.print(d(l), l.horizontalFlip, l.verticalFlip);
    debug.print(d(ws.shapes.addFormControl(xlButtonControl, 100, 100, 72, 24)));
    const c = ws.shapes.addFormControl(xlCheckBox, 100, 130, 72, 24);
    debug.print(d(c), c.controlFormat.value);
    try {
        ws.shapes.addFormControl(xlEditBox, 0, 0, 10, 10);
    } catch (e) {
        debug.print("edit box", e.code);
    }
    const o = ws.oleObjects().add("Forms.CommandButton.1", undefined, false, false, undefined, undefined, undefined, 300, 20, 90, 30);
    debug.print(o.name, o.object.caption, o.left, o.top, o.placement, ws.oleObjects().add("Forms.CommandButton.1").name);
    r.rotation = -30;
    debug.print(r.rotation, r.left);
    r.zOrder(msoSendToBack);
    debug.print(r.zOrderPosition, ws.shapes.item(1).name, ws.shapes.item(2).name);
    r.zOrder(msoBringForward);
    debug.print(r.zOrderPosition, ws.shapes.count);
    ws.shapes.item("Rounded Rectangle 2").delete();
    debug.print(ws.shapes.addShape(msoShapeOval, 0, 0, 10, 10).name);
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed[..printed.len() - 1],
        [
            // The objects of the drawing are numbered from 2 (the one there is 2): named with
            // their number less one.
            "Rounded Rectangle 2 1 10,20,100,50 A2 1 5 新しい",
            "Line Callout 1 3 2 30,40,60,60 A3 1",
            "TextBox 4 17 50,60,80,30 A4 1",
            "Straight Connector 5 9 100,10,100,50 B1 1 -1 0",
            // The controls from 1025, on whole pixels.
            "Button 1 8 99.75,99.75,72,24 B6 1",
            "Check Box 2 8 99.75,129.75,72,24 B7 2 -4146",
            "edit box 1004",
            "CommandButton1 CommandButton1 300 19.5 2 CommandButton2",
            "330 10",
            // The shape of the file as VBA names it.
            "1 Rounded Rectangle 2 Rectangle 1",
            "2 9",
        ],
        "{out}"
    );
    // A number deleted is not used again while the program runs.
    assert_eq!(printed[printed.len() - 1], "Oval 6", "{out}");
    let _ = std::fs::remove_dir_all(&dir);
}

/// Furigana in the stand-in as Excel 2021 gives them (ROADMAP 81): `Phonetics.Add` / `Item` /
/// `Delete`, `Phonetic.CharacterType` / `Text`, `Characters.PhoneticCharacters`, and
/// `SetPhonetic` / `GetPhonetic`, which take the readings from MS-IME where there is one (else
/// none, with a warning); `Phonetic.Visible` / `Phonetics.Visible`, and `Phonetic.Font` (the
/// font of the furigana; what it does not keep, remembered while the program runs).
#[test]
fn the_stand_in_gives_furigana_as_excel_does() {
    if !has_node() {
        return;
    }
    let dir = project("standin-phonetic", &mut sales(), &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"function runs(r: Excel.Range): string {
    let out = "";
    for (const p of r.phonetics) out += `${p.start}+${p.length}:${p.text} `;
    return out.trim();
}

export function go() {
    const c = Sheet1.range("H1");
    c.value = "東京都に行く";
    const p = c.phonetics;
    p.add(1, 3, "とうきょうと");
    p.add(5, 1, "い");
    debug.print(`${p.count} ${runs(c)} ${c.phonetic.text}`);
    try { p.add(2, 2, "きょう"); debug.print("overlap ok"); } catch (e) { debug.print(`overlap ${e.code}`); }
    debug.print(`${c.characters(1, 3).phoneticCharacters}|${c.characters(1, 2).phoneticCharacters}|`);
    c.phonetic.characterType = 2;
    debug.print(`${c.phonetic.characterType} ${runs(c)} ${c.phonetic.text}`);
    c.characters(2, 1).phoneticCharacters = "キ";
    debug.print(runs(c));
    p.item(2).delete();
    debug.print(runs(c));
    c.value = "東京都に行く";
    debug.print(`after a value: ${p.count} ${c.phonetic.characterType}`);
    // From MS-IME, where there is one.
    c.setPhonetic();
    debug.print(`set: ${runs(c)}`);
    debug.print(`get: ${Application.getPhonetic("東京ひらがな")}`);
    // ふりがなの表示: of the cells of a range, the empty ones too.
    debug.print(`visible: ${c.phonetic.visible}`);
    Sheet1.range("H1:H2").phonetic.visible = true;
    debug.print(`visible: ${c.phonetic.visible} ${Sheet1.range("H2").phonetics.visible}`);
    c.phonetics.visible = false;
    debug.print(`visible: ${c.phonetic.visible} ${Sheet1.range("H2").phonetic.visible}`);
    // ふりがなの設定's フォント.
    const f = c.phonetic.font;
    debug.print(`font: ${f.name} ${f.size} ${f.bold} ${f.underline} ${f.color} ${f.colorIndex}`);
    f.name = "メイリオ";
    f.size = 9;
    f.bold = true;
    f.underline = xlUnderlineStyleSingle;
    f.color = rgb(255, 0, 0);
    f.themeFont = 1;
    debug.print(`font: ${f.name} ${f.size} ${f.bold} ${f.italic} ${f.underline} ${f.color} ${f.colorIndex} ${f.themeFont}`);
    debug.print(`font of B2: ${Sheet1.range("B2").phonetic.font.name} ${Sheet1.range("B2").phonetic.font.bold}`);
    f.colorIndex = 5;
    debug.print(`font: ${f.color} ${f.colorIndex}`);
    f.colorIndex = xlColorIndexAutomatic;
    c.phonetics.font.underline = xlUnderlineStyleDouble;
    debug.print(`underline: ${f.underline}`);
    c.phonetics.font.underline = xlUnderlineStyleNone;
    debug.print(`font: ${f.color} ${f.colorIndex} ${f.underline}`);
    try { f.size = 500; debug.print("size ok"); } catch (e) { debug.print(`size ${e.code}`); }
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed[..6],
        [
            "2 1+3:トウキョウト 5+1:イ トウキョウトニイク",
            "overlap 1004",
            "トウキョウト||",
            "2 1+3:とうきょうと 5+1:い とうきょうとにいく",
            "2+1:き 5+1:い",
            "2+1:き",
        ],
        "{out}"
    );
    assert_eq!(printed[6], "after a value: 0 2", "the kind stays: {out}");
    assert_eq!(
        printed[9..],
        [
            "visible: false",
            "visible: true true",
            "visible: false true",
            "font: 游ゴシック 6 false -4142 0 -4105",
            "font: メイリオ 9 true false 2 255 3 1",
            "font of B2: 游ゴシック false",
            "font: 16711680 5",
            "underline: -4119",
            "font: 0 -4105 -4142",
            "size 1004",
        ],
        "{out}"
    );
    if err.contains("MS-IME") {
        assert_eq!(printed[7..9], ["set: ", "get: 東京ヒラガナ"], "{out}");
    } else {
        // (Excel 2021 gives these, from MS-IME.)
        assert_eq!(
            printed[7..9],
            ["set: 1+3:とうきょうと 5+1:い", "get: トウキョウヒラガナ"],
            "{out}"
        );
    }
    let _ = std::fs::remove_dir_all(&dir);
}

/// `TextFrame.HorizontalOverflow` / `VerticalOverflow` / `AutoSize` and `TextFrame2.AutoSize`
/// of the stand-in: as the file has them (`ras book edit`'s `textOverflow`, `textAutoFit`), and
/// as Excel 2021 adds a shape (clipped both ways, not sized to its text).
#[test]
fn the_stand_in_reads_and_sets_the_overflow_of_shapes_text() {
    if !has_node() {
        return;
    }
    let dir = project("standin-overflow", &mut sales(), &[]);
    let ops = r##"[{"op":"shape","sheet":"Sheet1","shape":"rect","at":"E2","text":"あ"},{"op":"object","sheet":"Sheet1","name":"正方形/長方形 1","textOverflow":true,"textAutoFit":true}]"##;
    let (code, _, err) = ras(&dir, &["book", "edit", "Book.xlsx", "--op", ops]);
    assert_eq!(code, 0, "{err}");
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"function d(s: Excel.Shape): string {
    const t: any = s.textFrame;
    const t2: any = s.textFrame2;
    return `${t.horizontalOverflow} ${t.verticalOverflow} ${t.autoSize} ${t2.autoSize}`;
}

export function go() {
    const ws = Sheet1;
    debug.print(d(ws.shapes(1)));
    const s = ws.shapes.addShape(msoShapeRectangle, 10, 20, 100, 50);
    debug.print(d(s));
    const t: any = s.textFrame;
    t.horizontalOverflow = 0;
    t.verticalOverflow = 2;
    const t2: any = s.textFrame2;
    t2.autoSize = 1;
    debug.print(d(s));
    // Sized to its text, as Excel sizes it (3 lines: 47.95 points): its top where it is.
    t2.textRange.text = "L1\rL2\rL3";
    debug.print(`${s.top} ${Math.round(s.height * 10) / 10} ${s.width}`);
    try { t.verticalOverflow = 3; debug.print("3 ok"); } catch (e) { debug.print(`3 ${e.code}`); }
    // Japanese lines (18.6 points), in the text box of the geometry: Excel 2021 gives 63.0,
    // 69.7, 88.6 and 125.2 (a little less than the geometry's text box would hold).
    let heights = "";
    for (const k of [msoShapeRectangle, msoShapeRoundedRectangle, msoShapeOval, msoShapeDiamond]) {
        const o = ws.shapes.addShape(k, 300, 20, 90, 40);
        const o2: any = o.textFrame2;
        o2.textRange.text = "行1\r行2\r行3";
        o2.autoSize = 1;
        heights += ` ${Math.round(o.height * 10) / 10}`;
    }
    debug.print(heights.trim());
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "0 0 true 1",
            "1 1 false 0",
            "0 2 true 1",
            "20 47.9 100",
            "3 1004",
            "63 69.8 89.1 126"
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// `Range.AutoFill`, `FillUp` / `FillLeft`, `Replace` and `Characters` of the stand-in, with the
/// `Change` events, as Excel 2021 does them.
#[test]
fn the_stand_in_fills_replaces_and_formats_characters_as_excel_does() {
    if !has_node() {
        return;
    }
    let dir = project(
        "standin-37",
        &mut sales(),
        &[(
            "objects/Sheet1.ras",
            r#"import { log } from "src/main";

@on("Worksheet.Change")
function changed(target: Excel.Range) {
    log(`Change ${target.address(false, false)}`);
}
"#,
        )],
    );
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"export function log(s: string) {
    debug.print(s);
}

function vals(r: Excel.Range): string {
    let out = "";
    for (const c of r.cells) out += `${c.formula}|`;
    return out;
}

export function go() {
    const ws = Sheet1;
    ws.range("E1:E2").value = [[1], [3]];
    ws.range("E1:E2").autoFill(ws.range("E1:E5"));
    log(vals(ws.range("E1:E5")));
    ws.range("F1").value = 5;
    ws.range("F1").autoFill(ws.range("F1:F3"));
    ws.range("G1").value = 5;
    ws.range("G1").autoFill(ws.range("G1:G3"), xlFillSeries);
    ws.range("H1").value = "第1回";
    ws.range("H1").autoFill(ws.range("H1:H3"));
    log(`${vals(ws.range("F1:F3"))} ${vals(ws.range("G1:G3"))} ${vals(ws.range("H1:H3"))}`);
    try {
        ws.range("E1").autoFill(ws.range("F2:F3"));
    } catch (e) {
        log(`bad ${e.code}`);
    }
    ws.range("I3").value = "末";
    ws.range("I1:I3").fillUp();
    log(vals(ws.range("I1:I3")));
    ws.range("A2:A4").replace("ん", "N");
    ws.range("B2").replace("3", "30");
    log(`${vals(ws.range("A2:A4"))} ${ws.range("B2").value} ${ws.range("B3").value} ${ws.range("C2").value}`);
    ws.range("J1").value = "あいうえお";
    const ch = ws.range("J1").characters(2, 2);
    ch.font.bold = true;
    log(`${ch.text} ${ch.font.bold} ${ws.range("J1").characters(1, 2).font.bold === null} ${ws.range("J1").characters(4).font.bold}`);
    ws.range("J1").characters(4, 1).text = "XY";
    log(`${ws.range("J1").value} ${ws.range("J1").characters(3, 1).font.bold} ${ws.range("J1").characters(4, 2).font.bold}`);
    try {
        log(ws.range("B2").characters(1, 1).text);
    } catch (e) {
        log(`number ${e.code}`);
    }
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "Change E1:E2",
            // `Change` of the cells filled.
            "Change E3:E5",
            "1|3|5|7|9|",
            "Change F1",
            "Change F2:F3",
            "Change G1",
            "Change G2:G3",
            "Change H1",
            "Change H2:H3",
            // A number alone is copied (as a series with `xlFillSeries`); a numbered text goes on.
            "5|5|5| 5|6|7| 第1回|第2回|第3回|",
            "bad 1004",
            "Change I3",
            // `Change` of the whole range.
            "Change I1:I3",
            "末|末|末|",
            "Change A2",
            "Change A3",
            // Of a range of one cell: that cell only.
            "Change B2",
            "りNご|みかN|ぶどう| 30 5 3000",
            "Change J1",
            "いう true true false",
            "Change J1",
            // The characters put in have the font of the first of those they replace.
            "あいうXYお true false",
            "number 1004",
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// The dialogs of the `dialog` module answer themselves from `answerDialog` and from
/// `ras run --dialog` (spec §14.11.15): the values go into the items, the button is pressed.
#[test]
fn the_stand_in_breaks_pages_as_excel_does() {
    if !has_node() {
        return;
    }
    let dir = project("standin-38", &mut sales(), &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"function log(s: string) {
    debug.print(s);
}

export function go() {
    const ws = Sheet1;
    ws.hPageBreaks.add(ws.range("C20"));
    ws.vPageBreaks.add(ws.range("E1"));
    // (Outside the cells printed, no page breaks, as in Excel.)
    log(`${ws.hPageBreaks.count} ${ws.vPageBreaks.count}`);
    ws.range("H40").value = "x";
    let out = "";
    for (const b of ws.hPageBreaks) if (b.type === xlPageBreakManual) out += `${b.location.address(false, false)} `;
    for (const b of ws.vPageBreaks) if (b.type === xlPageBreakManual) out += `${b.location.address(false, false)}`;
    log(out);
    log(`${ws.rows(20).pageBreak} ${ws.rows(21).pageBreak} ${ws.columns("E").pageBreak}`);
    try {
        log(`${ws.range("C20").pageBreak}`);
    } catch (e) {
        log(`cell ${e.code}`);
    }
    try {
        ws.hPageBreaks.add(ws.range("B1"));
    } catch (e) {
        log(`row 1 ${e.code}`);
    }
    ws.range("C30").pageBreak = xlPageBreakManual;
    log(`${ws.rows(30).pageBreak} ${ws.columns("C").pageBreak}`);
    ws.resetAllPageBreaks();
    log(`${ws.rows(20).pageBreak} ${ws.columns("E").pageBreak}`);
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "0 0",
            "A20 E1",
            "-4135 -4142 -4135",
            // (Of whole rows and columns only, as in Excel.)
            "cell 1004",
            "row 1 1004",
            // Put on a cell: above and left of it.
            "-4135 -4135",
            "-4142 -4142",
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// The outline of a sheet (spec §14.10.8): the same program gave these lines on Excel 2021.
/// `ras book edit` makes the same groups, and `ras book dump` lists them.
#[test]
fn the_stand_in_groups_rows_and_columns_as_excel_does() {
    if !has_node() {
        return;
    }
    let dir = project("standin-outline", &mut sales(), &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"function log(s: string) {
    debug.print(s);
}

function rowsOf(ws: Excel.Worksheet, a: int, b: int): string {
    let out = "";
    for (let i = a; i <= b; i++) {
        const r = ws.rows(i);
        out += ` ${i}:${r.outlineLevel}${r.hidden ? "h" : ""}${r.showDetail ? "" : "+"}`;
    }
    return out;
}

export function go() {
    const ws = Sheet1;
    // Of cells, `Group` takes the columns; of `Rows`, the rows.
    ws.range("A2:B4").group();
    log(`${ws.columns(1).outlineLevel} ${ws.columns(2).outlineLevel} ${ws.rows(2).outlineLevel}`);
    ws.range("A2:B4").ungroup();
    try { ws.range("A2:B4").ungroup(); } catch (e) { log(`ungroup ${e.code} ${e.description}`); }
    try { log(`${ws.range("A3").outlineLevel}`); } catch (e) { log(`cell ${e.code}`); }
    // Details under their subtotals (rows 5 and 9) and the total (row 10).
    ws.rows("2:9").group();
    ws.range("A2:A4").rows.group();
    ws.rows("6:8").group();
    log(`${ws.rows("2:4").outlineLevel} ${isNull(ws.rows("4:5").outlineLevel)}`);
    ws.rows(3).showDetail = false;
    log(rowsOf(ws, 1, 11));
    ws.rows(10).showDetail = false;
    ws.rows(10).showDetail = true;
    log(rowsOf(ws, 1, 11));
    try { ws.rows(10).showDetail = true; } catch (e) { log(`shown ${e.code}`); }
    try { ws.rows(11).showDetail = false; } catch (e) { log(`none ${e.code}`); }
    ws.outline.showLevels(2);
    log(rowsOf(ws, 1, 11));
    ws.outline.showLevels(1);
    log(rowsOf(ws, 1, 11));
    try { ws.outline.showLevels(9); } catch (e) { log(`levels ${e.code} ${e.description}`); }
    ws.outline.showLevels(8);
    for (let i = 0; i < 5; i++) ws.rows(3).group();
    try { ws.rows(3).group(); } catch (e) { log(`deep ${e.code} ${ws.rows(3).outlineLevel}`); }
    ws.rows(3).outlineLevel = 3;
    // The summaries above: row 5 sums up the rows under it.
    ws.outline.summaryRow = xlSummaryAbove;
    ws.rows(5).showDetail = false;
    log(`${ws.outline.summaryRow} ${ws.outline.summaryColumn}${rowsOf(ws, 4, 9)}`);
    ws.rows(5).showDetail = true;
    ws.outline.summaryRow = xlSummaryBelow;
    ws.range("A6:A7").clearOutline();
    log(rowsOf(ws, 1, 11));
}

export function keep() {
    const ws = Sheet1;
    ws.rows("2:3").group();
    ws.columns("B:C").group();
    ws.rows(4).showDetail = false;
    ws.outline.summaryColumn = xlSummaryOnLeft;
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "2 2 1",
            "ungroup 1004 Range クラスの Ungroup メソッドが失敗しました。",
            "cell 1004",
            "3 true",
            // A row of a group stands for the row that sums the group up.
            " 1:1 2:3h 3:3h 4:3h 5:2+ 6:3 7:3 8:3 9:2 10:1 11:1",
            // The group collapsed inside stays so when the outer one is shown again.
            " 1:1 2:3h 3:3h 4:3h 5:2+ 6:3 7:3 8:3 9:2 10:1 11:1",
            "shown 1004",
            "none 1004",
            " 1:1 2:3h 3:3h 4:3h 5:2+ 6:3h 7:3h 8:3h 9:2+ 10:1 11:1",
            // (The subtotals hidden with their rows stay marked collapsed.)
            " 1:1 2:3h 3:3h 4:3h 5:2h+ 6:3h 7:3h 8:3h 9:2h+ 10:1+ 11:1",
            "levels 1004 Outline クラスの ShowLevels メソッドが失敗しました。",
            "deep 1004 8",
            "0 -4152 4:3 5:2+ 6:3h 7:3h 8:3h 9:2",
            " 1:1 2:3 3:3 4:3 5:2 6:1 7:1 8:3 9:2 10:1 11:1",
        ],
        "{out}"
    );
    // Saved by the program: `ras book dump` lists the outline; `ras book edit` goes on from it.
    let (code, out, err) = ras(&dir, &["run", "keep", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    // (The workbook the program changed is saved beside the build, not over the project's.)
    std::fs::copy(
        dir.join("build/debug/workbooks/Book.xlsx"),
        dir.join("Book.xlsx"),
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["book", "dump", "Book.xlsx"]);
    assert_eq!(code, 0, "{out}{err}");
    assert!(
        out.contains("アウトライン: 行 2:3（レベル 2）、列 B:C（レベル 2）、詳細を表示しない 4:4、集計列は詳細の左"),
        "{out}"
    );
    let ops = r#"[{"op":"outline","range":"4:4","show":true},{"op":"group","range":"3:3"},{"op":"outline","range":"A:A","show":false},{"op":"outline","summaryRight":true}]"#;
    let (code, _, err) = ras(&dir, &["book", "edit", "Book.xlsx", "--op", ops]);
    assert_eq!(code, 0, "{err}");
    let (code, out, err) = ras(&dir, &["book", "dump", "Book.xlsx", "--format", "json"]);
    assert_eq!(code, 0, "{out}{err}");
    let dump: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(
        dump["sheets"][0]["outline"],
        serde_json::json!({
            "rows": [{ "range": "2:2", "level": 2 }, { "range": "3:3", "level": 3 }],
            "columns": [{ "range": "B:C", "level": 2 }],
            "collapsed": ["A:A"],
        }),
        "{out}"
    );
    let book = Book::open(&dir.join("Book.xlsx")).unwrap();
    assert_eq!(book.hidden(0, true, 1, 2), Some(true));
    assert_eq!(book.hidden(0, false, 1, 2), Some(false));
    let (code, _, err) = ras(
        &dir,
        &[
            "book",
            "edit",
            "Book.xlsx",
            "--op",
            r#"{"op":"ungroup","range":"8:9"}"#,
        ],
    );
    assert_eq!(code, 1, "{err}");
    assert!(err.contains("グループ化されていない"), "{err}");
    let _ = std::fs::remove_dir_all(&dir);
}

/// Charts (spec §14.10.8): the same program gave these lines on Excel 2021. The charts the
/// program leaves are saved with the workbook.
#[test]
fn the_stand_in_makes_and_changes_charts_as_excel_does() {
    if !has_node() {
        return;
    }
    let dir = project("standin-charts", &mut sales(), &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"function log(s: string) {
    debug.print(s);
}

function series(ch: object): string {
    let out = `n=${ch.seriesCollection().count} by=${ch.plotBy}`;
    for (const s of ch.seriesCollection()) out += ` | ${s.name} ${s.formula}`;
    return out;
}

export function go() {
    const ws = thisWorkbook.worksheets.add();
    ws.name = "G";
    ws.range("A1:D1").value = [["月", "東京", "大阪", "福岡"]];
    for (let r = 2; r <= 5; r++) {
        ws.cells(r, 1).value = `${r - 1}月`;
        for (let c = 2; c <= 4; c++) ws.cells(r, c).value = (r - 1) * 10 * (c - 1) + (c - 1);
    }
    ws.range("H1").select();
    const co = ws.chartObjects().add(100, 50, 300, 200);
    const ch = co.chart;
    log(`add ${co.name} type=${ch.chartType} title=${ch.hasTitle} legend=${ch.hasLegend} pos=${ch.legend.position} idx=${co.index} n=${ws.chartObjects().count} shapes=${ws.shapes.count}`);
    const rect = ws.shapes.addShape(msoShapeRectangle, 400, 1, 10, 10);
    try { log(`rect chart ${typeName(rect.chart)}`); } catch (e) { log(`rect chart ${e.code} ${e.description}`); }
    log(`box ${co.left} ${co.top} ${co.width} ${co.height} ${co.topLeftCell.address(false, false)} ${co.bottomRightCell.address(false, false)}`);
    log(`shape ${ws.shapes.item(1).name} ${ws.shapes.item(1).type} ${ws.shapes.item(1).hasChart} ${ws.shapes.item(2).hasChart} ${typeName(ws.shapes.item(1).chart)} ${typeName(co)} ${typeName(ch)} ${typeName(ws.chartObjects())}`);
    ch.setSourceData(ws.range("A1:D5"));
    log(`A1:D5 ${series(ch)}`);
    ch.setSourceData(ws.range("A1:D5"), xlRows);
    log(`A1:D5 rows ${series(ch)}`);
    ch.setSourceData(ws.range("B2:D5"), xlColumns);
    log(`B2:D5 cols ${series(ch)}`);
    ch.setSourceData(ws.range("A2:D5"), xlColumns);
    log(`A2:D5 cols ${series(ch)}`);
    ch.setSourceData(ws.range("B1:D5"), xlColumns);
    log(`B1:D5 cols ${series(ch)}`);
    ch.setSourceData(ws.range("A1:B5"), xlColumns);
    log(`A1:B5 cols ${series(ch)} title=${ch.hasTitle}`);
    ch.setSourceData(ws.range("B2:B5"), xlColumns);
    log(`B2:B5 ${series(ch)}`);
    ch.setSourceData(ws.range("A1:D5"), xlColumns);
    const s1 = ch.seriesCollection(1);
    const vals = s1.values;
    const xs = s1.xValues;
    log(`series ${typeName(s1)} ${s1.name} ${vals[1]} ${vals[4]} ${xs[1]} ${xs[4]} ${ch.seriesCollection("大阪").formula}`);
    try { ch.seriesCollection(9); log("series 9 ok"); } catch (e) { log(`series 9 ${e.code}`); }
    ch.chartType = xlLineMarkers;
    log(`type ${ch.chartType}`);
    try { log(`title ${ch.chartTitle.text}`); } catch (e) { log(`no title ${e.code}`); }
    ch.hasTitle = true;
    log(`title on ${ch.hasTitle} [${ch.chartTitle.text}]`);
    ch.chartTitle.text = "売上";
    log(`title set [${ch.chartTitle.text}] [${ch.chartTitle.caption}]`);
    ch.hasTitle = false;
    log(`title off ${ch.hasTitle}`);
    ch.legend.position = xlLegendPositionBottom;
    log(`legend ${ch.legend.position}`);
    ch.hasLegend = false;
    try { log(`legend off ${ch.hasLegend} ${ch.legend.position}`); } catch (e) { log(`no legend ${e.code}`); }
    ch.hasLegend = true;
    log(`legend on ${ch.legend.position}`);
    co.name = "売上グラフ";
    co.left = 200;
    log(`renamed ${ws.chartObjects("売上グラフ").name} ${ws.shapes.item("売上グラフ").left} ${ws.chartObjects(1).name}`);
    // AddChart2: of the selection
    ws.range("A1:D5").select();
    const sh = ws.shapes.addChart2(-1, xlBarStacked, 10, 300, 240, 160);
    log(`addChart2 ${sh.name} type=${sh.chart.chartType} title=${sh.chart.hasTitle} [${sh.chart.chartTitle.text}] legend=${sh.chart.legend.position} ${series(sh.chart)} n=${ws.chartObjects().count}`);
    ws.range("B3").select();
    const sh2 = ws.shapes.addChart2(-1, xlPie);
    log(`addChart2 cell ${sh2.name} type=${sh2.chart.chartType} ${sh2.width}x${sh2.height} ${series(sh2.chart)}`);
    ws.range("H20").select();
    const sh3 = ws.shapes.addChart2(-1, xlXYScatter);
    log(`addChart2 empty ${sh3.name} n=${sh3.chart.seriesCollection().count} title=${sh3.chart.hasTitle} legend=${sh3.chart.hasLegend}`);
    sh3.chart.setSourceData(ws.range("B2:D5"));
    log(`scatter type=${sh3.chart.chartType} ${series(sh3.chart)} legend=${sh3.chart.hasLegend}`);
    ws.range("A1:D5").select();
    const sh4 = ws.shapes.addChart2(-1, xlRadar, 300, 300);
    log(`radar legend=${sh4.chart.legend.position} ${sh4.width}x${sh4.height}`);
    let names = "";
    for (const c of ws.chartObjects()) names += `${c.name};`;
    log(`all ${names} ${ws.chartObjects().count}`);
    sh2.delete();
    ws.chartObjects(1).delete();
    names = "";
    for (const c of ws.chartObjects()) names += `${c.name};`;
    log(`after delete ${names} ${ws.chartObjects().count}`);
    try { ws.chartObjects("nope"); log("nope ok"); } catch (e) { log(`nope ${e.code} ${e.description}`); }
    try { ws.chartObjects(99); log("99 ok"); } catch (e) { log(`99 ${e.code} ${e.description}`); }
    try { sh.chart.seriesCollection("なし"); log("ser ok"); } catch (e) { log(`ser ${e.code}`); }
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "add Chart 1 type=51 title=false legend=true pos=-4152 idx=1 n=1 shapes=1",
            "rect chart -2147024809 このメンバーは、グラフ オブジェクトだけにアクセスできます。",
            "box 100 50 300 200 B3 H14",
            "shape Chart 1 3 -1 0 Chart ChartObject Chart ChartObjects",
            "A1:D5 n=3 by=2 | 東京 =SERIES(G!$B$1,G!$A$2:$A$5,G!$B$2:$B$5,1) | 大阪 =SERIES(G!$C$1,G!$A$2:$A$5,G!$C$2:$C$5,2) | 福岡 =SERIES(G!$D$1,G!$A$2:$A$5,G!$D$2:$D$5,3)",
            "A1:D5 rows n=4 by=1 | 1月 =SERIES(G!$A$2,G!$B$1:$D$1,G!$B$2:$D$2,1) | 2月 =SERIES(G!$A$3,G!$B$1:$D$1,G!$B$3:$D$3,2) | 3月 =SERIES(G!$A$4,G!$B$1:$D$1,G!$B$4:$D$4,3) | 4月 =SERIES(G!$A$5,G!$B$1:$D$1,G!$B$5:$D$5,4)",
            "B2:D5 cols n=3 by=2 | 系列1 =SERIES(,,G!$B$2:$B$5,1) | 系列2 =SERIES(,,G!$C$2:$C$5,2) | 系列3 =SERIES(,,G!$D$2:$D$5,3)",
            "A2:D5 cols n=3 by=2 | 系列1 =SERIES(,G!$A$2:$A$5,G!$B$2:$B$5,1) | 系列2 =SERIES(,G!$A$2:$A$5,G!$C$2:$C$5,2) | 系列3 =SERIES(,G!$A$2:$A$5,G!$D$2:$D$5,3)",
            "B1:D5 cols n=3 by=2 | 東京 =SERIES(G!$B$1,,G!$B$2:$B$5,1) | 大阪 =SERIES(G!$C$1,,G!$C$2:$C$5,2) | 福岡 =SERIES(G!$D$1,,G!$D$2:$D$5,3)",
            "A1:B5 cols n=1 by=2 | 東京 =SERIES(G!$B$1,G!$A$2:$A$5,G!$B$2:$B$5,1) title=false",
            "B2:B5 n=1 by=2 | 系列1 =SERIES(,,G!$B$2:$B$5,1)",
            "series Series 東京 11 41 1月 4月 =SERIES(G!$C$1,G!$A$2:$A$5,G!$C$2:$C$5,2)",
            "series 9 1004",
            "type 65",
            "no title -2147024809",
            "title on true [グラフ タイトル]",
            "title set [売上] [売上]",
            "title off false",
            "legend -4107",
            "no legend 1004",
            "legend on -4152",
            "renamed 売上グラフ 200 売上グラフ",
            "addChart2 Chart 3 type=58 title=true [グラフ タイトル] legend=-4107 n=3 by=2 | 東京 =SERIES(G!$B$1,G!$A$2:$A$5,G!$B$2:$B$5,1) | 大阪 =SERIES(G!$C$1,G!$A$2:$A$5,G!$C$2:$C$5,2) | 福岡 =SERIES(G!$D$1,G!$A$2:$A$5,G!$D$2:$D$5,3) n=2",
            "addChart2 cell Chart 4 type=5 360x216 n=3 by=2 | 東京 =SERIES(G!$B$1,G!$A$2:$A$5,G!$B$2:$B$5,1) | 大阪 =SERIES(G!$C$1,G!$A$2:$A$5,G!$C$2:$C$5,2) | 福岡 =SERIES(G!$D$1,G!$A$2:$A$5,G!$D$2:$D$5,3)",
            "addChart2 empty Chart 5 n=0 title=true legend=false",
            "scatter type=-4169 n=2 by=2 | 系列1 =SERIES(,G!$B$2:$B$5,G!$C$2:$C$5,1) | 系列2 =SERIES(,G!$B$2:$B$5,G!$D$2:$D$5,2) legend=false",
            "radar legend=-4160 360x216",
            "all 売上グラフ;Chart 3;Chart 4;Chart 5;Chart 6; 5",
            "after delete Chart 3;Chart 5;Chart 6; 3",
            "nope -2147024809 指定した名前のアイテムが見つかりませんでした。",
            "99 1004 'ChartObjects' メソッドは失敗しました: '_Worksheet' オブジェクト",
            "ser 1004",
        ],
        "{out}"
    );
    // Saved: the three charts left, as `ras book dump` lists them.
    let (code, out, err) = ras(
        &dir,
        &[
            "book",
            "dump",
            "build/debug/workbooks/Book.xlsx",
            "--format",
            "json",
        ],
    );
    assert_eq!(code, 0, "{out}{err}");
    let dump: serde_json::Value = serde_json::from_str(&out).unwrap();
    let sheet = dump["sheets"]
        .as_array()
        .unwrap()
        .iter()
        .find(|s| s["name"] == "G")
        .expect("the sheet added");
    let charts: Vec<(String, String, usize)> = sheet["objects"]
        .as_array()
        .unwrap()
        .iter()
        .filter(|o| o["kind"] == "chart")
        .map(|o| {
            (
                o["vbaName"]
                    .as_str()
                    .or(o["name"].as_str())
                    .unwrap()
                    .to_string(),
                o["chart"]["type"].as_str().unwrap().to_string(),
                o["chart"]["series"].as_array().unwrap().len(),
            )
        })
        .collect();
    assert_eq!(
        charts,
        [
            ("Chart 3".to_string(), "barStacked".to_string(), 3),
            ("Chart 5".to_string(), "scatter".to_string(), 2),
            ("Chart 6".to_string(), "radar".to_string(), 3),
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// `Range.TextToColumns` (spec §14.10.8): the same program gave these lines on Excel 2021
/// (what the cells hold, as `Formula`, the kind of `Value` and `NumberFormat` tell it; a time
/// alone is a number there, and the `Formula` of a date its number).
#[test]
fn the_stand_in_takes_texts_apart_into_columns_as_excel_does() {
    if !has_node() {
        return;
    }
    let dir = project(
        "standin-ttc",
        &mut sales(),
        &[(
            "objects/Sheet1.ras",
            r#"import { log } from "src/main";

@on("Worksheet.Change")
function changed(target: Excel.Range) {
    log(`Change ${target.address(false, false)}`);
}
"#,
        )],
    );
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r##"export function log(s: string) {
    debug.print(s);
}

function cells(ws: Excel.Worksheet, a: string): string {
    let out = "";
    for (const c of ws.range(a).cells) {
        const v = c.value;
        const kind = isEmpty(v) ? "" : typeName(v) === "String" ? "s" : typeName(v) === "Boolean" ? "b" : typeName(v) === "Date" ? "d" : "n";
        out += `${c.formula}:${kind}${c.numberFormat === "General" ? "" : `{${c.numberFormat}}`} | `;
    }
    return out;
}

export function go() {
    const ws = thisWorkbook.worksheets.add();
    ws.name = "T";
    const data = ["a,b,c", "1,2.5,x y", "2026/1/2,10:30,-5", "\"q,1\",'s,2',z", "a,,b,", "001,1e3,=1+2", "TRUE,50%,z", " lead, trail ,x"];
    ws.range("A1:A8").numberFormat = "@";
    for (let i = 0; i < 8; i++) ws.cells(i + 1, 1).value = data[i];
    try { ws.range("A1:A8").textToColumns(); log("default ok"); } catch (e) { log(`default ${e.code} ${e.description}`); }
    log(cells(ws, "A2:C2"));
    ws.range("A1:A8").textToColumns(comma: true, tab: false);
    for (let r = 1; r <= 8; r++) log(`r${r} ${cells(ws, `A${r}:E${r}`)}`);
    // What was given is remembered.
    ws.range("G1").value = "1,2;3";
    ws.range("G1").textToColumns();
    log(`again ${cells(ws, "G1:I1")}`);
    ws.range("G2").value = "a  b||c d";
    ws.range("G2").textToColumns(destination: ws.range("I2"), consecutiveDelimiter: true, comma: false, space: true, other: true, otherChar: "|");
    log(`consecutive ${cells(ws, "G2:M2")}`);
    ws.range("G3").value = "a  b||c d";
    ws.range("G3").textToColumns(destination: ws.range("I3"), consecutiveDelimiter: false);
    log(`each ${cells(ws, "G3:O3")}`);
    ws.range("G4").value = "\"q 1\" 's 2' z";
    ws.range("G4").textToColumns(destination: ws.range("I4"), textQualifier: xlTextQualifierSingleQuote, other: false);
    log(`single ${cells(ws, "I4:M4")}`);
    ws.range("G5").value = "\"q 1\" 's 2' z";
    ws.range("G5").textToColumns(destination: ws.range("I5"), textQualifier: xlTextQualifierNone);
    log(`none ${cells(ws, "I5:N5")}`);
    ws.range("G6").value = "001 002 003 1/2/26";
    ws.range("G6").textToColumns(destination: ws.range("I6"), textQualifier: xlTextQualifierDoubleQuote, fieldInfo: [[1, xlTextFormat], [2, xlSkipColumn], [3, xlGeneralFormat], [4, xlMDYFormat]]);
    log(`fields ${cells(ws, "I6:L6")}`);
    ws.range("G7").value = "abc12345xyz";
    ws.range("G7").textToColumns(destination: ws.range("I7"), dataType: xlFixedWidth, fieldInfo: [[0, 1], [3, 1], [8, 2]]);
    log(`fixed ${cells(ws, "I7:L7")}`);
    try { ws.range("A1:B8").textToColumns(dataType: xlDelimited, comma: true, space: false); log("two ok"); } catch (e) { log(`two ${e.code} ${e.description}`); }
    try { ws.range("U1:U3").textToColumns(); log("empty ok"); } catch (e) { log(`empty ${e.code} ${e.description}`); }
    // A formula, a number, an empty cell; a whole column.
    ws.range("Q1").formula = "=1+1";
    ws.range("Q2").value = "12,5";
    ws.range("Q4").value = "x,y";
    ws.range("R4").value = "old";
    ws.columns("Q").textToColumns();
    for (let r = 1; r <= 4; r++) log(`Q${r} ${cells(ws, `Q${r}:S${r}`)}`);
}

export function events() {
    const ws = Sheet1;
    application.enableEvents = false;
    ws.range("K1:Q9").clear();
    ws.range("K1").value = "a,b,c";
    ws.range("K2").value = "1,2";
    ws.range("K4").value = "x";
    ws.range("M6").value = "p;q";
    application.enableEvents = true;
    ws.range("K1:K4").textToColumns(dataType: xlDelimited, comma: true, tab: false, semicolon: false, space: false, other: false);
    log("done 1");
    ws.range("M6").textToColumns(destination: ws.range("O8"), semicolon: true);
    log("done 2");
    ws.range("K4").textToColumns();
    log("done 3");
}
"##,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "default ok",
            "1,2.5,x y:s{@} | : | : | ",
            "r1 a:s{@} | b:s | c:s | : | : | ",
            "r2 1:n{@} | 2.5:n | x y:s | : | : | ",
            "r3 46024:d{m/d/yyyy} | 0.4375:n{h:mm} | -5:n | : | : | ",
            "r4 q:s{@} | 1:n | 's:s | 2':s | z:s | ",
            "r5 a:s{@} | : | b:s | : | : | ",
            "r6 1:n{@} | 1000:n{0.00E+00} | =1+2:n | : | : | ",
            "r7 TRUE:b{@} | 0.5:n{0%} | z:s | : | : | ",
            "r8  lead:s{@} |  trail :s | x:s | : | : | ",
            "again 1:n | 2;3:s | : | ",
            "consecutive a  b||c d:s | : | a:s | b:s | c:s | d:s | : | ",
            "each a  b||c d:s | : | a:s | : | b:s | : | c:s | d:s | : | ",
            "single \"q:s | 1\":s | s 2:s | z:s | : | ",
            "none \"q:s | 1\":s | 's:s | 2':s | z:s | : | ",
            "fields 001:s{@} | 3:n | 46024:d{m/d/yyyy} | : | ",
            "fixed abc:s | 12345:n | xyz:s{@} | : | ",
            "two 1004 一度に変換できるのは 1 列だけです。範囲には複数の行を選択できますが、列は 1 列しか選択できません。1 列だけのセル範囲を選択し、再度実行してください。",
            "empty 1004 データが選択されていません。",
            "Q1 =1+1:n | : | : | ",
            "Q2 12,5:s | : | : | ",
            "Q3 : | : | : | ",
            "Q4 x,y:s | old:s | : | ",
        ],
        "{out}"
    );
    // No `Change` for the cells written, as in Excel.
    let (code, out, err) = ras(&dir, &["run", "events", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(printed, ["done 1", "done 2", "done 3",], "{out}");
    let _ = std::fs::remove_dir_all(&dir);
}

/// `PageSetup` (spec §14.10.8): the same program gave these lines on Excel 2021 (the paper and
/// its orientation, the scale and the pages fitted to, the margins, the header and the footer,
/// the title rows and columns, what Excel refuses, and the copy of a sheet).
#[test]
fn the_stand_in_keeps_the_page_setup_as_excel_does() {
    if !has_node() {
        return;
    }
    let dir = project("standin-pagesetup", &mut sales(), &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r##"function log(s: string) {
    debug.print(s);
}

function state(ps: Excel.PageSetup): string {
    return `${ps.orientation} ${ps.paperSize} z ${ps.zoom} ${ps.fitToPagesWide} ${ps.fitToPagesTall} m ${ps.leftMargin} ${ps.rightMargin} ${ps.topMargin} ${ps.bottomMargin} ${ps.headerMargin} ${ps.footerMargin} c ${ps.centerHorizontally} ${ps.centerVertically} g ${ps.printGridlines} ${ps.printHeadings} o ${ps.order} ${ps.blackAndWhite} ${ps.firstPageNumber} h [${ps.leftHeader}|${ps.centerHeader}|${ps.rightHeader}] f [${ps.leftFooter}|${ps.centerFooter}|${ps.rightFooter}] t [${ps.printTitleRows}|${ps.printTitleColumns}]`;
}

export function go() {
    const ws = thisWorkbook.worksheets.add();
    ws.name = "P";
    const ps = ws.pageSetup;
    log(`new ${state(ps)}`);
    log(`others ${ps.draft} ${ps.printComments} ${ps.printErrors} ${ps.scaleWithDocHeaderFooter} ${ps.alignMarginsHeaderFooter} ${ps.differentFirstPageHeaderFooter} ${ps.oddAndEvenPagesHeaderFooter}`);
    // 印刷の向き・サイズ
    ps.orientation = xlLandscape;
    log(`landscape ${ps.orientation}`);
    try { ps.orientation = 3; log("orientation 3 ok"); } catch (e) { log(`orientation 3: ${e.code}`); }
    ps.paperSize = xlPaperA3;
    log(`a3 ${ps.paperSize}`);
    try { ps.paperSize = 0; log("paper 0 ok"); } catch (e) { log(`paper 0: ${e.code}`); }
    ps.paperSize = xlPaperA4;
    // 拡大縮小
    ps.zoom = 80;
    log(`zoom ${ps.zoom} ${ps.fitToPagesWide} ${ps.fitToPagesTall}`);
    try { ps.zoom = 9; log("zoom 9 ok"); } catch (e) { log(`zoom 9: ${e.code}`); }
    try { ps.zoom = 401; log("zoom 401 ok"); } catch (e) { log(`zoom 401: ${e.code}`); }
    try { ps.zoom = true; log("zoom true ok"); } catch (e) { log(`zoom true: ${e.code}`); }
    ps.zoom = 55.6;
    log(`zoom 55.6 ${ps.zoom}`);
    ps.fitToPagesWide = 2;
    log(`wide 2 ${ps.zoom} ${ps.fitToPagesWide} ${ps.fitToPagesTall}`);
    ps.zoom = false;
    log(`fit ${ps.zoom} ${ps.fitToPagesWide} ${ps.fitToPagesTall}`);
    ps.fitToPagesTall = false;
    log(`tall auto ${ps.zoom} ${ps.fitToPagesWide} ${ps.fitToPagesTall}`);
    try { ps.fitToPagesWide = 0; log("wide 0 ok"); } catch (e) { log(`wide 0: ${e.code}`); }
    try { ps.fitToPagesWide = true; log("wide true ok"); } catch (e) { log(`wide true: ${e.code}`); }
    ps.fitToPagesWide = 1.6;
    log(`wide 1.6 ${ps.fitToPagesWide}`);
    ps.zoom = 70;
    log(`zoom again ${ps.zoom} ${ps.fitToPagesWide} ${ps.fitToPagesTall}`);
    // 余白
    ps.leftMargin = 36;
    ps.rightMargin = application.centimetersToPoints(1);
    ps.topMargin = application.inchesToPoints(1);
    ps.bottomMargin = 10.3;
    ps.headerMargin = 0;
    ps.footerMargin = 14.4;
    log(`margins ${ps.leftMargin} ${ps.rightMargin} ${ps.topMargin} ${ps.bottomMargin} ${ps.headerMargin} ${ps.footerMargin}`);
    // ページ中央・枠線・見出し・順序
    ps.centerHorizontally = true;
    ps.centerVertically = true;
    ps.printGridlines = true;
    ps.printHeadings = true;
    ps.blackAndWhite = true;
    ps.order = xlOverThenDown;
    try { ps.order = 3; log("order 3 ok"); } catch (e) { log(`order 3: ${e.code}`); }
    ps.firstPageNumber = 3;
    log(`first ${ps.firstPageNumber}`);
    ps.firstPageNumber = xlAutomatic;
    log(`first auto ${ps.firstPageNumber}`);
    ps.firstPageNumber = 5;
    // ヘッダーとフッター
    ps.leftHeader = "left &D x";
    ps.centerHeader = "&A";
    ps.rightHeader = "&P / &N";
    ps.leftFooter = "&\"Arial,Bold\"&14Big";
    ps.centerFooter = "a && b &Z&F";
    ps.rightFooter = "12&T";
    log(`headers [${ps.leftHeader}|${ps.centerHeader}|${ps.rightHeader}] [${ps.leftFooter}|${ps.centerFooter}|${ps.rightFooter}]`);
    try { ps.centerHeader = string(250, "x"); log("long ok"); } catch (e) { log(`long: ${e.code}`); }
    ps.centerHeader = "top&Rright now";
    log(`moved [${ps.leftHeader}|${ps.centerHeader}|${ps.rightHeader}]`);
    ps.centerHeader = "";
    ps.rightHeader = "";
    log(`cleared [${ps.leftHeader}|${ps.centerHeader}|${ps.rightHeader}]`);
    // 印刷タイトル
    ps.printTitleRows = "$1:$2";
    ps.printTitleColumns = "A:B";
    log(`titles [${ps.printTitleRows}|${ps.printTitleColumns}]`);
    ps.printTitleRows = "3:3";
    log(`3:3 [${ps.printTitleRows}]`);
    ps.printTitleRows = "A1:B2";
    log(`A1:B2 [${ps.printTitleRows}]`);
    ps.printTitleColumns = "B2";
    log(`B2 [${ps.printTitleColumns}]`);
    try { ps.printTitleRows = "3"; log("rows 3 ok"); } catch (e) { log(`rows 3: ${e.code}`); }
    try { ps.printTitleRows = "A:B"; log("rows A:B ok"); } catch (e) { log(`rows A:B: ${e.code}`); }
    try { ps.printTitleRows = "xyz"; log("rows xyz ok"); } catch (e) { log(`rows xyz: ${e.code}`); }
    try { ps.printTitleRows = "Sheet1!1:1"; log("rows other ok"); } catch (e) { log(`rows other: ${e.code}`); }
    try { ps.printTitleRows = "1:2,5:6"; log("rows two ok"); } catch (e) { log(`rows two: ${e.code}`); }
    try { ps.printTitleColumns = "1:2"; log("cols 1:2 ok"); } catch (e) { log(`cols 1:2: ${e.code}`); }
    ps.printTitleRows = "";
    log(`rows off [${ps.printTitleRows}|${ps.printTitleColumns}]`);
    ps.printTitleColumns = "";
    log(`cols off [${ps.printTitleRows}|${ps.printTitleColumns}]`);
    ps.printTitleRows = "$1:$1";
    log(`end ${state(ps)}`);
    // A copy of the sheet is printed the same way.
    ws.copy(after: ws);
    const copy = thisWorkbook.worksheets(ws.index + 1);
    log(`copy ${state(copy.pageSetup)}`);
    // Another sheet is as it was.
    log(`other ${state(Sheet1.pageSetup)}`);
}
"##,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "new 1 9 z 100 1 1 m 50.4 50.4 54 54 21.6 21.6 c false false g false false o 1 false -4105 h [||] f [||] t [|]",
            "others false -4142 0 true true false false",
            "landscape 2",
            "orientation 3: 1004",
            "a3 8",
            "paper 0: 1004",
            "zoom 80 1 1",
            "zoom 9: 1004",
            "zoom 401: 1004",
            "zoom true: 1004",
            "zoom 55.6 55",
            "wide 2 55 2 1",
            "fit false 2 1",
            "tall auto false 2 false",
            "wide 0: 1004",
            "wide true: 1004",
            "wide 1.6 1",
            "zoom again 70 1 false",
            "margins 36 28.3464566929134 72 10.3 0 14.4",
            "order 3: 1004",
            "first 3",
            "first auto -4105",
            "headers [left &D x|&A|&P / &N] [&\"Arial,Bold\"&14Big|a && b &Z&F|12&T]",
            "long: 1004",
            "moved [left &D x|top|&P / &Nright now]",
            "cleared [left &D x||]",
            "titles [$1:$2|$A:$B]",
            "3:3 [$3:$3]",
            "A1:B2 [$1:$2]",
            "B2 [$B:$B]",
            "rows 3: 1004",
            "rows A:B: 1004",
            "rows xyz: 1004",
            "rows other: 1004",
            "rows two: 1004",
            "cols 1:2: 1004",
            "rows off [|$B:$B]",
            "cols off [|]",
            "end 2 9 z 70 1 false m 36 28.3464566929134 72 10.3 0 14.4 c true true g true true o 2 true 5 h [left &D x||] f [&\"Arial,Bold\"&14Big|a && b &Z&F|12&T] t [$1:$1|]",
            "copy 2 9 z 70 1 false m 36 28.3464566929134 72 10.3 0 14.4 c true true g true true o 2 true 5 h [left &D x||] f [&\"Arial,Bold\"&14Big|a && b &Z&F|12&T] t [$1:$1|]",
            "other 1 9 z 100 1 1 m 50.4 50.4 54 54 21.6 21.6 c false false g false false o 1 false -4105 h [||] f [||] t [|]",
        ],
        "{out}"
    );
    // What was set is in the workbook the run saved.
    let saved = dir.join("build/debug/workbooks/Book.xlsx");
    let (code, out, err) = ras(
        &dir,
        &["book", "dump", saved.to_str().unwrap(), "--format", "json"],
    );
    assert_eq!(code, 0, "{out}{err}");
    let dump: serde_json::Value = serde_json::from_str(&out).unwrap();
    let sheet = dump["sheets"]
        .as_array()
        .unwrap()
        .iter()
        .find(|s| s["name"] == "P")
        .unwrap();
    let setup = &sheet["pageSetup"];
    assert_eq!(setup["orientation"], "landscape", "{setup}");
    assert_eq!(setup["scale"], 70, "{setup}");
    assert_eq!(setup["titleRows"], "1:1", "{setup}");
    assert_eq!(setup["header"]["left"], "left &D x", "{setup}");
    assert_eq!(setup["firstPageNumber"], 5, "{setup}");
    let _ = std::fs::remove_dir_all(&dir);
}

/// `HPageBreak.Location` set and `DragOff` (spec §14.10.8), what dragging a break in the page
/// break preview does: the same program gave these lines on Excel 2021 (the breaks moved, those
/// passed taken away, the scale lowered when a page is made longer, the print area, the title
/// rows, a sheet fitted to pages).
#[test]
fn the_stand_in_moves_page_breaks_as_excel_does() {
    if !has_node() {
        return;
    }
    // (A workbook of 游ゴシック, as Excel makes it: what the breaks below were measured on.)
    let mut book = sales();
    book.set_default_font("游ゴシック", 11.0);
    let dir = project("standin-breakmove", &mut book, &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r##"function log(s: string) {
    debug.print(s);
}

function rows(ws: Excel.Worksheet): string {
    let out = "";
    for (const b of ws.hPageBreaks) out += `${b.location.row}${b.type === xlPageBreakManual ? "m" : "a"} `;
    return `${out}zoom ${ws.pageSetup.zoom}`;
}

function fresh(name: string): Excel.Worksheet {
    const ws = thisWorkbook.worksheets.add();
    ws.name = name;
    ws.rows("1:120").rowHeight = 18.75;
    ws.range("A1").value = 1;
    ws.range("C120").value = 1;
    ws.activate();
    activeWindow.view = xlPageBreakPreview;
    return ws;
}

export function go() {
    let ws = fresh("A");
    log(`start ${rows(ws)}`);
    ws.hPageBreaks(1).location = ws.range("A30");
    log(`up 30 ${rows(ws)}`);
    ws.hPageBreaks(1).location = ws.range("A35");
    log(`35 ${rows(ws)}`);
    ws.hPageBreaks(1).location = ws.range("A50");
    log(`50 ${rows(ws)}`);
    ws.hPageBreaks(1).location = ws.range("C45");
    log(`C45 ${rows(ws)}`);
    ws.hPageBreaks(1).location = ws.range("A1");
    log(`row 1 ${rows(ws)}`);
    try { ws.hPageBreaks(1).location = ws.range("A121"); log("row121 ok"); } catch (e) { log(`row121 ${e.code}`); }
    // Past the breaks set by hand.
    ws = fresh("D");
    ws.hPageBreaks.add(ws.range("A20"));
    ws.hPageBreaks.add(ws.range("A30"));
    log(`two ${rows(ws)}`);
    ws.hPageBreaks(1).location = ws.range("A33");
    log(`20 to 33 ${rows(ws)}`);
    ws.hPageBreaks(2).location = ws.range("A30");
    log(`72 to 30 ${rows(ws)}`);
    ws.hPageBreaks(2).location = ws.range("A60");
    log(`69 to 60 ${rows(ws)}`);
    // Dragged off.
    ws.hPageBreaks(1).dragOff(xlUp, 1);
    log(`off 30 ${rows(ws)}`);
    ws.hPageBreaks(2).dragOff(xlUp, 1);
    log(`off 60 ${rows(ws)}`);
    ws.hPageBreaks(2).dragOff(xlUp, 1);
    log(`auto up ${rows(ws)}`);
    // A later break moved down: the pages before it stay.
    ws.hPageBreaks(2).location = ws.range("A100");
    log(`79 to 100 ${rows(ws)}`);
    ws.hPageBreaks(2).location = ws.range("A120");
    log(`100 to 120 ${rows(ws)}`);
    ws = fresh("G");
    ws.hPageBreaks(1).dragOff(xlDown, 1);
    log(`auto down ${ws.hPageBreaks.count} ${ws.pageSetup.zoom}`);
    // In a print area.
    ws = fresh("E");
    ws.pageSetup.printArea = "$A$5:$C$100";
    log(`area ${rows(ws)}`);
    ws.hPageBreaks(1).location = ws.range("B20");
    log(`20 ${rows(ws)}`);
    ws.hPageBreaks(1).location = ws.range("B60");
    log(`60 ${rows(ws)}`);
    try { ws.hPageBreaks(1).location = ws.range("B3"); log("row3 ok"); } catch (e) { log(`row3 ${e.code}`); }
    try { ws.hPageBreaks(1).location = ws.range("B101"); log("row101 ok"); } catch (e) { log(`row101 ${e.code}`); }
    ws.hPageBreaks(1).location = ws.range("B5");
    log(`5 ${rows(ws)}`);
    // With title rows.
    ws = fresh("J");
    ws.pageSetup.printTitleRows = "$1:$3";
    log(`titles ${rows(ws)}`);
    ws.hPageBreaks(1).location = ws.range("A45");
    log(`45 ${rows(ws)}`);
    ws.hPageBreaks(2).location = ws.range("A95");
    log(`95 ${rows(ws)}`);
    // Fitted to one page across.
    ws = fresh("F");
    ws.pageSetup.zoom = false;
    ws.pageSetup.fitToPagesWide = 1;
    ws.pageSetup.fitToPagesTall = false;
    ws.hPageBreaks(1).location = ws.range("A20");
    log(`fit ${ws.hPageBreaks(1).location.row}${ws.hPageBreaks(1).type === xlPageBreakManual ? "m" : "a"} ${ws.pageSetup.zoom} ${ws.pageSetup.fitToPagesWide} ${ws.pageSetup.fitToPagesTall}`);
}
"##,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "start 40a 79a 118a zoom 100",
            "up 30 30m 69a 108a zoom 100",
            "35 35m 74a 113a zoom 100",
            "50 50m 99a zoom 80",
            "C45 45m 94a zoom 80",
            "row 1 50a 99a zoom 80",
            "row121 1004",
            "two 20m 30m 69a 108a zoom 100",
            "20 to 33 33m 72a 111a zoom 100",
            "72 to 30 30m 69a 108a zoom 100",
            "69 to 60 30m 60m 99a zoom 100",
            "off 30 40a 60m 99a zoom 100",
            "off 60 40a 79a 118a zoom 100",
            "auto up 40a 79a 118a zoom 100",
            "79 to 100 40m 100m zoom 65",
            "100 to 120 40m 120m zoom 49",
            "auto down 0 32",
            "area 44a 83a zoom 100",
            "20 20m 59a 98a zoom 100",
            "60 60m zoom 72",
            "row3 1004",
            "row101 1004",
            "5 60a zoom 72",
            "titles 40a 76a 112a zoom 100",
            "45 45m 89a zoom 84",
            "95 45m 95m zoom 74",
            "fit 20m false 1 false",
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// `Workbook.IsAddin`: True for a workbook opened from an `.xlam`, False otherwise, and it
/// can be set; `FileFormat` follows the file's extension (55 for an add-in).
#[test]
fn the_stand_in_tells_an_add_in() {
    if !has_node() {
        return;
    }
    let dir = project(
        "standin-isaddin",
        &mut sales(),
        &[(
            "src/main.ras",
            r#"export function go() {
    const wb = thisWorkbook;
    debug.print("book", wb.isAddin, wb.fileFormat);
    wb.isAddin = true;
    debug.print("set", wb.isAddin);
    wb.isAddin = false;
    debug.print("unset", wb.isAddin);
    const addin = workbooks.open(wb.path + "/Tools.xlam");
    debug.print("addin", addin.name, addin.isAddin, addin.fileFormat);
    addin.isAddin = false;
    debug.print("shown", addin.isAddin);
    addin.close(false);
}
"#,
        )],
    );
    std::fs::write(
        dir.join("Tools.xlam"),
        ras_ovba::create_workbook(ras_ovba::BookKind::Xlam, &["Sheet1"]),
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "book false 51",
            "set true",
            "unset false",
            "addin Tools.xlam true 55",
            "shown false",
        ],
        "{err}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// `Workbook.Protect` / `Unprotect` / `ProtectStructure` (spec §14.10.8): the same program gave
/// these lines on Excel 2021 (the passwords, `Protect` on a protected workbook taking the
/// protection off, and what a protected structure refuses).
#[test]
fn the_stand_in_protects_the_workbook_as_excel_does() {
    if !has_node() {
        return;
    }
    let mut book = sales();
    book.add_sheet(1, Some("Sheet2")).unwrap();
    book.add_sheet(2, Some("Sheet3")).unwrap();
    let dir = project("standin-protectbook", &mut book, &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r##"function log(s: string) {
    debug.print(s);
}

function state(): string {
    return `${thisWorkbook.protectStructure} ${thisWorkbook.protectWindows} ${thisWorkbook.worksheets.count}`;
}

export function go() {
    const wb = thisWorkbook;
    log(`new ${state()}`);
    wb.protect();
    log(`protect ${state()}`);
    wb.unprotect();
    log(`unprotect ${state()}`);
    wb.unprotect();
    log(`again ${state()}`);
    wb.protect("pw");
    log(`password ${state()}`);
    try { wb.unprotect("wrong"); log("wrong ok"); } catch (e) { log(`wrong ${e.code} ${e.description}`); }
    try { wb.unprotect(); log("none ok"); } catch (e) { log(`none ${e.code}`); }
    try { wb.protect("other"); log("other ok"); } catch (e) { log(`other ${e.code}`); }
    log(`still ${state()}`);
    // Protected again with its password: the protection goes, as Excel has it.
    wb.protect("pw");
    log(`toggle ${state()}`);
    wb.protect("pw", false);
    log(`no structure ${state()}`);
    wb.protect("", true);
    log(`empty ${state()}`);
    wb.unprotect("anything");
    log(`any ${state()}`);
    wb.protect("pw", true, true);
    log(`both ${state()}`);
    // What a protected structure refuses.
    const ws = Sheet1;
    try { wb.worksheets.add(); log("add ok"); } catch (e) { log(`add ${e.code}`); }
    try { ws.name = "Renamed"; log("rename ok"); } catch (e) { log(`rename ${e.code}`); }
    try { ws.delete(); log("delete ok"); } catch (e) { log(`delete ${e.code}`); }
    try { ws.move(after: Sheet3); log("move ok"); } catch (e) { log(`move ${e.code}`); }
    try { ws.copy(after: Sheet3); log("copy ok"); } catch (e) { log(`copy ${e.code}`); }
    try { ws.visible = xlSheetHidden; log("hide ok"); } catch (e) { log(`hide ${e.code}`); }
    try { ws.tab.color = 255; log("tab ok"); } catch (e) { log(`tab ${e.code}`); }
    log(`sheets ${state()} ${ws.name} ${ws.index} ${ws.visible}`);
    // What it does not.
    ws.range("H1").value = 5;
    ws.rows(1).insert();
    log(`cells ${ws.range("H2").value}`);
    ws.rows(1).delete();
    wb.names.add("probe", "=Sheet1!$A$1");
    log(`name ${wb.names("probe").refersTo}`);
    wb.names("probe").delete();
    Sheet2.activate();
    log(`active ${activeSheet.name}`);
    Sheet1.activate();
    wb.unprotect("pw");
    wb.worksheets.add(after: Sheet3);
    log(`end ${state()}`);
}

export function keep() {
    thisWorkbook.protect("pw");
}
"##,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "new false false 3",
            "protect true false 3",
            "unprotect false false 3",
            "again false false 3",
            "password true false 3",
            "wrong 1004 入力したパスワードが間違っています。CapsLock キーの状態に注意して、大文字と小文字が正しく使われていることを確認してください。",
            "none 1004",
            "other 1004",
            "still true false 3",
            "toggle false false 3",
            "no structure false false 3",
            "empty true false 3",
            "any false false 3",
            "both true false 3",
            "add 1004",
            "rename 1004",
            "delete 1004",
            "move 1004",
            "copy 1004",
            "hide 1004",
            "tab 1004",
            "sheets true false 3 Sheet1 1 -1",
            "cells 5",
            "name =Sheet1!$A$1",
            "active Sheet2",
            "end false false 4",
        ],
        "{out}"
    );
    // The protection is saved with the workbook, the password as Excel hashes it.
    let (code, out, err) = ras(&dir, &["run", "keep", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    std::fs::copy(
        dir.join("build/debug/workbooks/Book.xlsx"),
        dir.join("Saved.xlsx"),
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["book", "dump", "Saved.xlsx"]);
    assert_eq!(code, 0, "{out}{err}");
    assert!(
        out.contains("ブックの保護: シート構成（パスワードあり）"),
        "{out}"
    );
    let off = r#"{"op":"protectWorkbook","on":false,"password":"bad"}"#;
    let (code, _, err) = ras(&dir, &["book", "edit", "Saved.xlsx", "--op", off]);
    assert_ne!(code, 0);
    assert!(err.contains("入力したパスワードが間違っています"), "{err}");
    let off = r#"{"op":"protectWorkbook","on":false,"password":"pw"}"#;
    let (code, _, err) = ras(&dir, &["book", "edit", "Saved.xlsx", "--op", off]);
    assert_eq!(code, 0, "{err}");
    let (_, out, _) = ras(&dir, &["book", "dump", "Saved.xlsx"]);
    assert!(!out.contains("ブックの保護"), "{out}");
    let _ = std::fs::remove_dir_all(&dir);
}

/// スレッド形式のコメント (spec §14.10.8): `Range.AddCommentThreaded`, `CommentThreaded` and
/// `Worksheet.CommentsThreaded` as Microsoft 365 documents them (Excel 2021 refuses them to
/// VBA, so there is nothing to compare with on it), kept in the saved workbook with the note
/// Excel shows in their place.
#[test]
fn the_stand_in_keeps_threaded_comments() {
    if !has_node() {
        return;
    }
    let mut book = sales();
    book.add_sheet(1, Some("Sheet2")).unwrap();
    book.set_note(0, at("B2").start, Some("a note"), "me")
        .unwrap();
    let dir = project("standin-threads", &mut book, &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r##"function log(s: string) {
    debug.print(s);
}

function show(ws: Excel.Worksheet): string {
    let out = `${ws.commentsThreaded.count}:`;
    for (const c of ws.commentsThreaded) {
        out += ` ${(c.parent as Excel.Range).address(false, false)}=${c.text()}(${c.replies.count}${c.resolved ? ",done" : ""})`;
    }
    return out;
}

export function go() {
    const ws = Sheet1;
    log(`none ${ws.range("C3").commentThreaded === null} ${show(ws)}`);
    const c = ws.range("C3").addCommentThreaded("first comment");
    log(`added ${c.text()} by ${c.author.name === application.userName} ${c.resolved} ${c.replies.count} ${typeName(c.date)} ${show(ws)}`);
    try { ws.range("C3").addCommentThreaded("again"); log("again ok"); } catch (e) { log(`again ${e.code}`); }
    try { ws.range("B2").addCommentThreaded("on a note"); log("note ok"); } catch (e) { log(`on a note ${e.code}`); }
    try { ws.range("C3").addComment("a note"); log("add note ok"); } catch (e) { log(`note on a comment ${e.code}`); }
    const r = c.addReply("a reply");
    c.addReply("another");
    log(`replies ${c.replies.count} ${c.replies(1).text()} ${c.replies(2).text()} parent ${(r.parent as Excel.CommentThreaded).text()}`);
    r.addReply("to the reply");
    log(`nested ${c.replies.count} ${c.replies(3).text()}`);
    c.text("edited");
    r.text("reply edited");
    log(`edited ${ws.range("C3").commentThreaded.text()} ${c.replies(1).text()}`);
    c.resolved = true;
    log(`resolved ${c.resolved} ${show(ws)}`);
    c.resolved = false;
    c.replies(2).delete();
    log(`reply gone ${c.replies.count} ${c.replies(1).text()} ${c.replies(2).text()}`);
    ws.range("E5").addCommentThreaded("second");
    ws.range("A9").addCommentThreaded("third");
    log(`three ${show(ws)} notes ${ws.comments.count}`);
    log(`item ${ws.commentsThreaded(2).text()} next ${ws.commentsThreaded(1).next().text()}`);
    try { log(`${ws.commentsThreaded(9).text()}`); } catch (e) { log(`item 9: ${e.code}`); }
    ws.range("E5").commentThreaded.delete();
    log(`deleted ${ws.range("E5").commentThreaded === null} ${show(ws)}`);
    ws.range("A8:A10").clearComments();
    log(`cleared ${show(ws)}`);
    try { c.replies(5).text(); } catch (e) { log(`reply 5: ${e.code}`); }
    ws.range("C3").commentThreaded.delete();
    try { log(c.text()); } catch (e) { log(`gone ${e.code}`); }
    log(`end ${show(ws)} notes ${ws.comments.count}`);
}

export function keep() {
    const c = Sheet1.range("C3").addCommentThreaded("kept");
    c.addReply("with a reply");
    Sheet2.range("A1").addCommentThreaded("done").resolved = true;
}
"##,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "none true 0:",
            "added first comment by true false 0 Date 1: C3=first comment(0)",
            "again 1004",
            "on a note 1004",
            "note on a comment 1004",
            "replies 2 a reply another parent first comment",
            // (A reply to a reply is a reply to the thread.)
            "nested 3 to the reply",
            "edited edited reply edited",
            "resolved true 1: C3=edited(3,done)",
            "reply gone 2 reply edited to the reply",
            // (The notes Excel keeps beside the threads are not among the sheet's notes.)
            "three 3: C3=edited(2) E5=second(0) A9=third(0) notes 1",
            "item second next second",
            "item 9: 9",
            "deleted true 2: C3=edited(2) A9=third(0)",
            "cleared 1: C3=edited(2)",
            "reply 5: 9",
            "gone 424",
            "end 0: notes 1",
        ],
        "{out}"
    );
    // Saved with the workbook: `ras book dump` lists them, `ras book edit` goes on from them.
    let (code, out, err) = ras(&dir, &["run", "keep", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    std::fs::copy(
        dir.join("build/debug/workbooks/Book.xlsx"),
        dir.join("Saved.xlsx"),
    )
    .unwrap();
    let ops = r#"[{"op":"comment","sheet":"Sheet1","range":"C3","reply":"from the edit","author":"Sato","date":"2026-12-06T03:04:05.00"},{"op":"comment","sheet":"Sheet2","range":"A1","resolved":false}]"#;
    let (code, _, err) = ras(&dir, &["book", "edit", "Saved.xlsx", "--op", ops]);
    assert_eq!(code, 0, "{err}");
    let (code, out, err) = ras(&dir, &["book", "dump", "Saved.xlsx", "--format", "json"]);
    assert_eq!(code, 0, "{out}{err}");
    let dump: serde_json::Value = serde_json::from_str(&out).unwrap();
    let first = &dump["sheets"][0]["comments"][0];
    assert_eq!(first["cell"], "C3", "{first}");
    assert_eq!(first["text"], "kept", "{first}");
    assert_eq!(first["replies"][0]["text"], "with a reply", "{first}");
    assert_eq!(first["replies"][1]["text"], "from the edit", "{first}");
    assert_eq!(first["replies"][1]["author"], "Sato", "{first}");
    assert_eq!(
        first["replies"][1]["date"], "2026-12-06T03:04:05.00",
        "{first}"
    );
    let second = &dump["sheets"][1]["comments"][0];
    assert_eq!(
        (second["text"].clone(), second["resolved"].clone()),
        (serde_json::json!("done"), serde_json::json!(false)),
        "{second}"
    );
    // (The notes of the sheet: its own only.)
    assert_eq!(
        dump["sheets"][0]["notes"].as_array().unwrap().len(),
        1,
        "{dump}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// `Range.AutoFilter` by a color (spec §14.10.8): the same program gave these lines on Excel
/// 2021 (the fill and the font's color of the cells, no fill, the automatic font color, what a
/// conditional format shows, with a filter of another column, replaced by a filter by values).
#[test]
fn the_stand_in_filters_by_color_as_excel_does() {
    if !has_node() {
        return;
    }
    let dir = project("standin-colorfilter", &mut sales(), &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r##"function log(s: string) {
    debug.print(s);
}

function shown(ws: Excel.Worksheet): string {
    let out = "";
    for (let r = 2; r <= 11; r++) if (!ws.rows(r).hidden) out += `${r} `;
    return `[${out.trim()}] ${ws.filterMode}`;
}

export function go() {
    const ws = thisWorkbook.worksheets.add();
    ws.name = "C";
    ws.range("A1:C1").value = [["name", "n", "icon"]];
    for (let r = 2; r <= 11; r++) {
        ws.cells(r, 1).value = `r${r}`;
        ws.cells(r, 2).value = r;
        ws.cells(r, 3).value = r;
    }
    ws.range("A2").interior.color = 65535;
    ws.range("A5").interior.color = 65535;
    ws.range("A3").interior.color = 255;
    ws.range("A7").interior.color = 12874308;
    ws.range("A4").font.color = 255;
    ws.range("A5").font.color = 255;
    ws.range("A6").font.color = 16711680;
    const fc = ws.range("B2:B11").formatConditions.add(xlCellValue, xlGreater, "=8");
    fc.interior.color = 5296274;
    ws.range("B2").interior.color = 5296274;
    const rng = ws.range("A1:C11");
    rng.autoFilter(1, 65535, xlFilterCellColor);
    log(`yellow ${shown(ws)}`);
    rng.autoFilter(1, 255, xlFilterCellColor);
    log(`red ${shown(ws)}`);
    rng.autoFilter(1, ws.range("A7").interior.color, xlFilterCellColor);
    log(`theme ${shown(ws)}`);
    rng.autoFilter(1, 123, xlFilterCellColor);
    log(`no such color ${shown(ws)}`);
    rng.autoFilter(field: 1, operator: xlFilterNoFill);
    log(`no fill ${shown(ws)}`);
    rng.autoFilter(1, 255, xlFilterFontColor);
    log(`font red ${shown(ws)}`);
    rng.autoFilter(field: 1, operator: xlFilterAutomaticFontColor);
    log(`font automatic ${shown(ws)}`);
    rng.autoFilter(1, 0, xlFilterFontColor);
    log(`font black ${shown(ws)}`);
    rng.autoFilter(1);
    log(`cleared ${shown(ws)}`);
    // What a conditional format shows counts.
    rng.autoFilter(2, 5296274, xlFilterCellColor);
    log(`shown green ${shown(ws)}`);
    rng.autoFilter(field: 2, operator: xlFilterNoFill);
    log(`shown no fill ${shown(ws)}`);
    rng.autoFilter(2);
    // With another column, and a filter by values in its place.
    rng.autoFilter(1, 65535, xlFilterCellColor);
    rng.autoFilter(2, ">=5");
    log(`both ${shown(ws)}`);
    rng.autoFilter(1, "r5");
    log(`values ${shown(ws)}`);
    ws.showAllData();
    log(`all ${shown(ws)}`);
    rng.autoFilter(1, 65535, xlFilterCellColor);
    ws.range("A9").interior.color = 65535;
    log(`not applied again ${shown(ws)}`);
    ws.autoFilterMode = false;
    log(`off ${shown(ws)}`);
}

export function keep() {
    const ws = Sheet1;
    ws.range("A1:B1").value = [["k", "v"]];
    for (let r = 2; r <= 6; r++) ws.cells(r, 1).value = r;
    ws.range("A3").interior.color = 65535;
    ws.range("A5").interior.color = 65535;
    ws.range("A1:B6").autoFilter(1, 65535, xlFilterCellColor);
}
"##,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "yellow [2 5] true",
            "red [3] true",
            "theme [7] true",
            "no such color [] true",
            "no fill [4 6 8 9 10 11] true",
            "font red [4 5] true",
            "font automatic [2 3 7 8 9 10 11] true",
            "font black [] true",
            "cleared [2 3 4 5 6 7 8 9 10 11] false",
            "shown green [2 9 10 11] true",
            "shown no fill [3 4 5 6 7 8] true",
            "both [5] true",
            "values [5] true",
            "all [2 3 4 5 6 7 8 9 10 11] false",
            "not applied again [2 5] true",
            "off [2 3 4 5 6 7 8 9 10 11] false",
        ],
        "{out}"
    );
    // Saved with the workbook: the filter says the color, as Excel writes it.
    let (code, out, err) = ras(&dir, &["run", "keep", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let saved = std::fs::read(dir.join("build/debug/workbooks/Book.xlsx")).unwrap();
    let mut again = Book::open_bytes(&saved).unwrap();
    let view = again.sheet_view(0, 50, 20, None).unwrap();
    assert_eq!(
        view["filterColumns"]["0"]["fill"], "#FFFF00",
        "{}",
        view["filterColumns"]
    );
    assert!(again.filter_mode(0));
    let _ = std::fs::remove_dir_all(&dir);
}

/// Sorting by a color or an icon (`Worksheet.Sort` with `SortOn`), as the same program sorts in
/// Excel 2021 (the lines are Excel's).
#[test]
fn the_stand_in_sorts_by_color_and_icon_as_excel_does() {
    if !has_node() {
        return;
    }
    let dir = project(
        "standin-colorsort",
        &mut sales(),
        &[(
            "src/main.ras",
            r##"function log(s: string) {
    debug.print(s);
}

function names(ws: Excel.Worksheet): string {
    let out = "";
    for (let r = 2; r <= 11; r++) out += `${ws.cells(r, 5).value} `;
    return out.trim();
}

// Fills (3, 8 yellow; 5, 10 red), font colors (4, 9 red; 6 blue) in E; numbers in F, a
// conditional format's fill on F > 8; values for 3 arrows in G (text in row 5).
function fill(ws: Excel.Worksheet) {
    const icons: any[] = [9, 2, 11, "x", 5, 3, 10, 6, 7, 4];
    ws.range("E1:G1").value = [["name", "n", "icon"]];
    ws.range("E2:G11").interior.pattern = xlNone;
    ws.range("E2:G11").font.colorIndex = xlColorIndexAutomatic;
    for (let r = 2; r <= 11; r++) {
        ws.cells(r, 5).value = `r${r}`;
        ws.cells(r, 6).value = r;
        ws.cells(r, 7).value = icons[r - 2];
    }
    ws.range("E3").interior.color = 65535;
    ws.range("E8").interior.color = 65535;
    ws.range("E5").interior.color = 255;
    ws.range("E10").interior.color = 255;
    ws.range("E4").font.color = 255;
    ws.range("E9").font.color = 255;
    ws.range("E6").font.color = 16711680;
}

function apply(ws: Excel.Worksheet): string {
    ws.sort.setRange(ws.range("E1:G11"));
    ws.sort.header = xlYes;
    ws.sort.apply();
    const out = names(ws);
    fill(ws);
    return out;
}

function byColor(ws: Excel.Worksheet, column: string, on: Excel.XlSortOn, color: any, order: Excel.XlSortOrder): string {
    ws.sort.sortFields.clear();
    const f = ws.sort.sortFields.add(ws.range(column + "2:" + column + "11"), on, order);
    if (color !== null) f.sortOnValue.color = color;
    return apply(ws);
}

function byIcon(ws: Excel.Worksheet, index: int, set: int, order: Excel.XlSortOrder): string {
    ws.sort.sortFields.clear();
    const f = ws.sort.sortFields.add(ws.range("G2:G11"), xlSortOnIcon, order);
    if (index > 0) f.setIcon(thisWorkbook.iconSets(set).item(index));
    return apply(ws);
}

function tryIt(what: string, f: () => string) {
    try {
        log(`${what} ${f()}`);
    } catch (e) {
        log(`${what} error ${e.code}`);
    }
}

export function main() {
    // (The conditional formats are in the workbook: F2:F11 > 8 green, 3 arrows on G2:G11.)
    const ws = Sheet1;
    fill(ws);
    log(`yellow top ${byColor(ws, "E", xlSortOnCellColor, 65535, xlAscending)}`);
    log(`yellow bottom ${byColor(ws, "E", xlSortOnCellColor, 65535, xlDescending)}`);
    log(`red font top ${byColor(ws, "E", xlSortOnFontColor, 255, xlAscending)}`);
    log(`red font bottom ${byColor(ws, "E", xlSortOnFontColor, 255, xlDescending)}`);
    log(`no fill top ${byColor(ws, "E", xlSortOnCellColor, null, xlAscending)}`);
    log(`automatic font top ${byColor(ws, "E", xlSortOnFontColor, null, xlAscending)}`);
    log(`black font top ${byColor(ws, "E", xlSortOnFontColor, 0, xlAscending)}`);
    log(`white top ${byColor(ws, "E", xlSortOnCellColor, 16777215, xlAscending)}`);
    log(`absent top ${byColor(ws, "E", xlSortOnCellColor, 123, xlAscending)}`);
    log(`shown green top ${byColor(ws, "F", xlSortOnCellColor, 5296274, xlAscending)}`);
    // Several keys.
    ws.sort.sortFields.clear();
    ws.sort.sortFields.add(ws.range("E2:E11"), xlSortOnCellColor, xlAscending).sortOnValue.color = 255;
    ws.sort.sortFields.add(ws.range("E2:E11"), xlSortOnCellColor, xlAscending).sortOnValue.color = 65535;
    log(`red then yellow ${apply(ws)}`);
    ws.sort.sortFields.clear();
    ws.sort.sortFields.add(ws.range("E2:E11"), xlSortOnCellColor, xlAscending).sortOnValue.color = 255;
    ws.sort.sortFields.add(ws.range("F2:F11"), xlSortOnValues, xlDescending);
    log(`red then values ${apply(ws)}`);
    // Icons.
    log(`icon 1 top ${byIcon(ws, 1, 1, xlAscending)}`);
    log(`icon 3 top ${byIcon(ws, 3, 1, xlAscending)}`);
    log(`icon 2 bottom ${byIcon(ws, 2, 1, xlDescending)}`);
    log(`no icon top ${byIcon(ws, 0, 1, xlAscending)}`);
    log(`no icon bottom ${byIcon(ws, 0, 1, xlDescending)}`);
    log(`other set ${byIcon(ws, 1, 4, xlAscending)}`);
    // What the fields read.
    ws.sort.sortFields.clear();
    const f = ws.sort.sortFields.add(ws.range("E2:E11"), xlSortOnCellColor, xlDescending);
    log(`fill before ${f.sortOnValue.color} ${f.sortOnValue.pattern}`);
    f.sortOnValue.color = 255;
    log(`fill after ${f.sortOn} ${f.order} ${f.sortOnValue.color} ${f.sortOnValue.pattern} ${typeName(f.sortOnValue)}`);
    const g = ws.sort.sortFields.add(ws.range("E2:E11"), xlSortOnFontColor, xlAscending);
    log(`font ${g.sortOnValue.color} ${typeName(g.sortOnValue)} ${g.priority}`);
    const v = ws.sort.sortFields.add(ws.range("E2:E11"), xlSortOnValues, xlAscending);
    tryIt("values sortOnValue", () => `${v.sortOnValue === null} ${ws.sort.sortFields.count}`);
    const i = ws.sort.sortFields.add(ws.range("G2:G11"), xlSortOnIcon, xlAscending);
    tryIt("icon before", () => `${i.sortOnValue === null}`);
    i.setIcon(thisWorkbook.iconSets(1).item(2));
    log(`icon after ${typeName(i.sortOnValue)} ${i.sortOnValue.index}`);
    // What is refused.
    tryIt("sortOn 4", () => `${ws.sort.sortFields.add(ws.range("E2:E11"), 4, xlAscending).sortOn}`);
    tryIt("order 3", () => `${ws.sort.sortFields.add(ws.range("E2:E11"), xlSortOnValues, 3).order}`);
    tryIt("setIcon on a fill key", () => {
        f.setIcon(thisWorkbook.iconSets(1).item(1));
        return "ok";
    });
    tryIt("set sortOn 7", () => {
        v.sortOn = 7;
        return "ok";
    });
    tryIt("set order 3", () => {
        v.order = 3;
        return "ok";
    });
    v.sortOn = xlSortOnCellColor;
    log(`changed to fill ${typeName(v.sortOnValue)}`);
    v.delete();
    log(`deleted ${ws.sort.sortFields.count} ${i.priority}`);
}
"##,
        )],
    );
    // The conditional formats (the stand-in does not make icon sets).
    let (code, out, err) = ras(
        &dir,
        &[
            "book",
            "edit",
            "--sheet",
            "Sheet1",
            "--op",
            r##"[{"op":"conditional","range":"F2:F11","type":"cellIs","operator":"greaterThan","values":["8"],"format":{"fill":"#92D050"}},{"op":"conditional","range":"G2:G11","type":"iconSet","icons":"3Arrows"}]"##,
        ],
    );
    assert_eq!(code, 0, "{out}{err}");
    let (code, out, err) = ras(&dir, &["run", "main", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "yellow top r3 r8 r2 r4 r5 r6 r7 r9 r10 r11",
            "yellow bottom r2 r4 r5 r6 r7 r9 r10 r11 r3 r8",
            "red font top r4 r9 r2 r3 r5 r6 r7 r8 r10 r11",
            "red font bottom r2 r3 r5 r6 r7 r8 r10 r11 r4 r9",
            "no fill top r2 r4 r6 r7 r9 r11 r3 r5 r8 r10",
            "automatic font top r2 r3 r5 r7 r8 r10 r11 r4 r6 r9",
            "black font top r2 r3 r5 r7 r8 r10 r11 r4 r6 r9",
            "white top r2 r3 r4 r5 r6 r7 r8 r9 r10 r11",
            "absent top r2 r3 r4 r5 r6 r7 r8 r9 r10 r11",
            "shown green top r9 r10 r11 r2 r3 r4 r5 r6 r7 r8",
            "red then yellow r5 r10 r3 r8 r2 r4 r6 r7 r9 r11",
            "red then values r10 r5 r11 r9 r8 r7 r6 r4 r3 r2",
            "icon 1 top r3 r7 r11 r2 r4 r5 r6 r8 r9 r10",
            "icon 3 top r2 r4 r8 r3 r5 r6 r7 r9 r10 r11",
            "icon 2 bottom r2 r3 r4 r5 r7 r8 r11 r6 r9 r10",
            "no icon top r5 r2 r3 r4 r6 r7 r8 r9 r10 r11",
            "no icon bottom r2 r3 r4 r6 r7 r8 r9 r10 r11 r5",
            "other set r2 r3 r4 r5 r6 r7 r8 r9 r10 r11",
            "fill before 16777215 -4142",
            "fill after 1 2 255 1 Interior",
            "font 0 Font 2",
            "values sortOnValue error 1004",
            "icon before true",
            "icon after Icon 2",
            "sortOn 4 error 1004",
            "order 3 error 1004",
            "setIcon on a fill key error 1004",
            "set sortOn 7 error 5",
            "set order 3 error 5",
            "changed to fill Interior",
            "deleted 3 3",
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// The rest of `PageSetup` (簡易印刷, the notes and the errors, the headers and footers of the
/// first and the even pages, the pictures of headers and footers), as the same program sets it
/// in Excel 2021 (the lines are Excel's, run with the pictures' full paths), saved with the
/// workbook.
#[test]
fn the_stand_in_sets_the_rest_of_the_page_setup_as_excel_does() {
    if !has_node() {
        return;
    }
    let dir = project(
        "standin-pagesetup-rest",
        &mut sales(),
        &[(
            "src/main.ras",
            r##"function log(s: string) {
    debug.print(s);
}

function tryIt(what: string, f: () => string) {
    try {
        log(`${what} ${f()}`);
    } catch (e) {
        log(`${what} error ${e.code}`);
    }
}

export function main() {
    const ws = Sheet1;
    const ps = ws.pageSetup;
    const folder = "";
    log(`defaults ${ps.draft} ${ps.printComments} ${ps.printErrors} ${ps.printNotes} ${ps.differentFirstPageHeaderFooter} ${ps.oddAndEvenPagesHeaderFooter} ${ps.scaleWithDocHeaderFooter} ${ps.alignMarginsHeaderFooter}`);
    tryIt("draft true", () => { ps.draft = true; return `${ps.draft}`; });
    tryIt("draft 5", () => { ps.draft = 5 as any; return `${ps.draft}`; });
    tryIt("draft 0", () => { ps.draft = 0 as any; return `${ps.draft}`; });
    tryIt("draft text", () => { ps.draft = "x" as any; return `${ps.draft}`; });
    tryIt("comments 1", () => { ps.printComments = xlPrintSheetEnd; return `${ps.printComments} ${ps.printNotes}`; });
    tryIt("comments 16", () => { ps.printComments = xlPrintInPlace; return `${ps.printComments} ${ps.printNotes}`; });
    tryIt("comments 2", () => { ps.printComments = 2 as any; return `${ps.printComments}`; });
    tryIt("comments none", () => { ps.printComments = xlPrintNoComments; return `${ps.printComments} ${ps.printNotes}`; });
    tryIt("notes true", () => { ps.printNotes = true; return `${ps.printComments} ${ps.printNotes}`; });
    tryIt("notes false", () => { ps.printNotes = false; return `${ps.printComments} ${ps.printNotes}`; });
    tryIt("errors blank", () => { ps.printErrors = xlPrintErrorsBlank; return `${ps.printErrors}`; });
    tryIt("errors dash", () => { ps.printErrors = xlPrintErrorsDash; return `${ps.printErrors}`; });
    tryIt("errors NA", () => { ps.printErrors = xlPrintErrorsNA; return `${ps.printErrors}`; });
    tryIt("errors 4", () => { ps.printErrors = 4 as any; return `${ps.printErrors}`; });
    tryIt("errors -1", () => { ps.printErrors = -1 as any; return `${ps.printErrors}`; });
    tryIt("first page", () => { ps.differentFirstPageHeaderFooter = true; ps.firstPage.centerHeader.text = "First &P"; ps.firstPage.leftFooter.text = "FL"; return `${ps.differentFirstPageHeaderFooter} [${ps.firstPage.centerHeader.text}] [${ps.firstPage.leftFooter.text}] [${ps.firstPage.rightHeader.text}]`; });
    tryIt("even page", () => { ps.oddAndEvenPagesHeaderFooter = true; ps.evenPage.rightHeader.text = "Even &P"; ps.evenPage.centerFooter.text = "EF"; ps.centerHeader = "Odd &P"; return `${ps.oddAndEvenPagesHeaderFooter} [${ps.evenPage.rightHeader.text}] [${ps.evenPage.centerFooter.text}] [${ps.centerHeader}]`; });
    tryIt("first off keeps", () => { ps.differentFirstPageHeaderFooter = false; return `[${ps.firstPage.centerHeader.text}]`; });
    tryIt("set while off", () => { ps.firstPage.rightHeader.text = "FR"; return `[${ps.firstPage.rightHeader.text}] ${ps.differentFirstPageHeaderFooter}`; });
    tryIt("first page again", () => { ps.differentFirstPageHeaderFooter = true; ps.firstPage.rightHeader.text = ""; return `[${ps.firstPage.rightHeader.text}]`; });
    tryIt("even 256", () => { ps.evenPage.centerHeader.text = "a".repeat(256); return "ok"; });
    tryIt("even 253", () => { ps.evenPage.centerHeader.text = "a".repeat(253); return `${ps.evenPage.centerHeader.text.length}`; });
    ps.evenPage.centerHeader.text = "";
    tryIt("odd page", () => `[${ps.oddPage.centerHeader.text}]`);
    tryIt("scale align", () => { ps.scaleWithDocHeaderFooter = false; ps.alignMarginsHeaderFooter = false; return `${ps.scaleWithDocHeaderFooter} ${ps.alignMarginsHeaderFooter}`; });
    ps.scaleWithDocHeaderFooter = true;
    ps.alignMarginsHeaderFooter = true;
    // Pictures.
    tryIt("picture before", () => `[${ps.leftHeaderPicture.filename}]`);
    tryIt("picture", () => { ps.leftHeaderPicture.filename = folder + "red.png"; return `[${ps.leftHeaderPicture.filename}] ${ps.leftHeaderPicture.height} ${ps.leftHeaderPicture.width} [${ps.leftHeader}]`; });
    tryIt("code", () => { ps.leftHeader = "&G"; return `[${ps.leftHeader}]`; });
    tryIt("height 30", () => { ps.leftHeaderPicture.height = 30; return `${ps.leftHeaderPicture.height} ${ps.leftHeaderPicture.width}`; });
    tryIt("width 30", () => { ps.leftHeaderPicture.width = 30; return `${ps.leftHeaderPicture.height} ${ps.leftHeaderPicture.width}`; });
    tryIt("missing", () => { ps.rightHeaderPicture.filename = folder + "nope.png"; return `[${ps.rightHeaderPicture.filename}]`; });
    tryIt("footer picture", () => { ps.centerFooterPicture.filename = folder + "blue.png"; ps.centerFooter = "Page &P &G"; return `[${ps.centerFooterPicture.filename}] ${ps.centerFooterPicture.height}`; });
    tryIt("first page picture", () => { ps.firstPage.centerHeader.picture.filename = folder + "blue.png"; ps.firstPage.centerHeader.text = "&G"; return `[${ps.firstPage.centerHeader.picture.filename}] ${ps.firstPage.centerHeader.picture.width}`; });
    tryIt("removed", () => { ps.centerFooterPicture.filename = ""; return `[${ps.centerFooterPicture.filename}] [${ps.centerFooter}]`; });
    ps.printComments = xlPrintSheetEnd;
    ps.printErrors = xlPrintErrorsDash;
    ps.draft = true;
    thisWorkbook.save();
}
"##,
        )],
    );
    // Pictures of 40 × 20 and 30 × 30 pixels.
    let png = |w: u32, h: u32| {
        let mut data = vec![0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 13];
        data.extend(b"IHDR");
        data.extend(w.to_be_bytes());
        data.extend(h.to_be_bytes());
        data.extend([8, 2, 0, 0, 0, 0, 0, 0, 0]);
        data.extend([0, 0, 0, 0]);
        data.extend(b"IEND");
        data.extend([0xAE, 0x42, 0x60, 0x82]);
        data
    };
    std::fs::write(dir.join("red.png"), png(40, 20)).unwrap();
    std::fs::write(dir.join("blue.png"), png(30, 30)).unwrap();
    let (code, out, err) = ras(&dir, &["run", "main", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "defaults false -4142 0 false false false true true",
            "draft true true",
            "draft 5 true",
            "draft 0 false",
            "draft text error 13",
            "comments 1 1 true",
            "comments 16 16 true",
            "comments 2 error 1004",
            "comments none -4142 false",
            "notes true 1 true",
            "notes false -4142 false",
            "errors blank 1",
            "errors dash 2",
            "errors NA 3",
            "errors 4 error 5",
            "errors -1 error 5",
            "first page true [First &P] [FL] []",
            "even page true [Even &P] [EF] [Odd &P]",
            "first off keeps [First &P]",
            "set while off [FR] false",
            "first page again []",
            "even 256 error 1004",
            "even 253 error 7",
            "odd page error 438",
            "scale align false false",
            "picture before error 1004",
            "picture [red.png] 15 30 []",
            "code [&G]",
            "height 30 30 60",
            "width 30 15 30",
            "missing error 1004",
            "footer picture [blue.png] 22.5",
            "first page picture [blue.png] 22.5",
            "removed [] [Page &P &G]",
        ],
        "{out}"
    );
    // Saved: Excel 2021 reads the same workbook as the one it saved itself (p7/ps/check.ps1).
    let saved = std::fs::read(dir.join("build/debug/workbooks/Book.xlsx")).unwrap();
    let again = Book::open_bytes(&saved).unwrap();
    let p = again.page_setup(0).unwrap();
    assert_eq!(p["draft"], serde_json::json!(true));
    assert_eq!(p["printComments"], serde_json::json!("atEnd"));
    assert_eq!(p["printErrors"], serde_json::json!("dash"));
    assert_eq!(p["firstHeader"], serde_json::json!(["", "&G", ""]));
    assert_eq!(p["evenHeader"], serde_json::json!(["", "", "Even &P"]));
    assert_eq!(
        p["pictures"]["LH"],
        serde_json::json!({ "title": "red", "width": 30.0, "height": 15.0 })
    );
    assert_eq!(p["pictures"]["CHFIRST"]["title"], serde_json::json!("blue"));
    assert!(p["pictures"].get("CF").is_none());
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn dialogs_are_answered_without_being_shown() {
    if !has_node() {
        return;
    }
    let dir = project("dialog-answers", &mut sales(), &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"import { Dialog, choose, answerDialog, answeredDialogs, unusedDialogAnswers } from "dialog";

export function pick() {
    debug.print(choose("保存しますか？", ["保存", "別名", "やめる"], title: "保存", cancel: 2));
}

export function form() {
    const d = new Dialog("出力", "設定");
    const kind = d.select("形式", ["CSV", "TSV"]);
    const file = d.text("出力先").required("出力先を入れてください");
    const head = d.checkbox("見出し", true);
    const sheets = d.list("シート", ["A", "B", "C"], multi: true);
    d.onChange((f) => { Sheet1.range("F1").value = f.label; });
    const r = d.show();
    debug.print(r, kind.text, file.text, head.checked, sheets.selected.join(";"), Sheet1.range("F1").value);
}

export function inCode() {
    answerDialog("別名");
    answerDialog("×");
    answerDialog("余り");
    pick();
    pick();
    debug.print(answeredDialogs().join(" / "), unusedDialogAnswers().join(","));
    answerDialog("出力先=|OK");
    form();
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(
        &dir,
        &[
            "run",
            "form",
            "--no-diff",
            "--dialog",
            "形式=1|出力先=C:/a.tsv|見出し=false|シート=A,C|OK",
            "--dialog",
            "余り",
        ],
    );
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "0 TSV C:/a.tsv false A;C シート",
            "[Dialog] 「出力」 設定 → OK",
            "[Dialog] 使わなかった応答: 余り",
        ],
        "{out}"
    );
    let (code, out, err) = ras(&dir, &["run", "inCode", "--no-diff"]);
    assert_eq!(code, 1, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed[..3],
        [
            "1",
            "-1",
            "「保存」 保存しますか？ → 別名 / 「保存」 保存しますか？ → × 余り",
        ],
        "{out}"
    );
    // A button that does not close the dialog (a rule fails) is error 5, with why.
    assert!(
        err.contains("実行時エラー 5") && err.contains("出力先: 出力先を入れてください"),
        "{err}"
    );
    let (code, _, err) = ras(&dir, &["run", "pick", "--no-diff", "--dialog", "閉じる"]);
    assert_eq!(code, 1);
    assert!(
        err.contains("ボタン「閉じる」はありません（保存 / 別名 / やめる）"),
        "{err}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// The window of a workbook on the stand-in (roadmap 25): what the sheets' views keep (the
/// zoom, the view, frozen panes, the selection) and the sheet the workbook opens at, saved and
/// read again. The lines are what Excel 2021 gives for the same program.
#[test]
fn the_stand_in_keeps_the_window_of_a_workbook() {
    if !has_node() {
        return;
    }
    let dir = project("window", &mut sales(), &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"export function go() {
    const wb = workbooks.add();
    const w = application.activeWindow;
    debug.print(w.caption, w.zoom, w.view, wb.windows.count, application.windows(wb.name).caption == w.caption, isEmpty(wb.linkSources(1)));
    const s1 = wb.worksheets(1);
    s1.range("B3").select();
    w.freezePanes = true;
    w.zoom = 90;
    s1.range("C5:D6").select();
    s1.range("D6").activate();
    debug.print(w.splitRow, w.splitColumn, w.scrollRow, w.scrollColumn, application.selection.address(false, false), application.activeCell.address(false, false));
    try {
        w.zoom = 5;
    } catch (e) {
        debug.print("zoom", e.code);
    }
    const s2 = wb.worksheets.add(after: s1);
    s2.range("E5").select();
    w.view = xlPageBreakPreview;
    debug.print(w.zoom, w.freezePanes);
    s1.activate();
    debug.print(application.selection.address(false, false), application.activeCell.address(false, false), w.zoom);
    s2.activate();
    application.displayAlerts = false;
    wb.saveAs(projectDir() + "/out.xlsx", xlOpenXMLWorkbook);
    wb.close(false);
    const again = workbooks.open(projectDir() + "/out.xlsx");
    const w2 = again.windows(1);
    debug.print(again.activeSheet.name, application.activeCell.address(false, false), w2.freezePanes, w2.zoom, w2.view);
    again.worksheets(1).activate();
    debug.print(application.selection.address(false, false), w2.freezePanes, w2.splitRow, w2.zoom);
    again.close(false);
}

function projectDir(): string {
    return thisWorkbook.path;
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "Book1 100 1 1 true true",
            // Frozen above and left of B3 (the window starts at A1); a cell of the selection
            // made active keeps the selection.
            "2 1 3 2 C5:D6 D6",
            "zoom 1004",
            // The page break preview of a new sheet is at 60%.
            "60 false",
            // Each sheet keeps its selection and its zoom.
            "C5:D6 D6 90",
            // Saved at the sheet that was active, with its selection.
            "Sheet2 E5 false 60 2",
            "C5:D6 true 2 90",
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// `Application.OnTime` and another Excel (`CreateObject("Excel.Application")`) on the stand-in,
/// as Excel 2021 does them: the calls asked for run at `DoEvents` (not during `Wait`) and once
/// the program has ended, in the order of their times (the last one asked for first among those
/// of the same time); the other Excel is another process with its own module variables.
#[test]
fn the_stand_in_calls_on_time_and_starts_another_excel() {
    if !has_node() {
        return;
    }
    let dir = project("ontime", &mut sales(), &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"let log = "";

export function tickA() {
    log += "A;";
}

export function tickB() {
    log += "B;";
}

export function order() {
    const t = now();
    application.onTime(t, "tickA");
    application.onTime(t, "main.tickB");
    application.onTime(t - timeSerial(0, 0, 1), "tickB");
    application.onTime(t + timeSerial(0, 0, 1), "'Book.xlsx'!main.tickA");
    application.onTime(t + timeSerial(0, 0, 9), "tickA");
    application.onTime(t + timeSerial(0, 0, 9), "tickA", schedule: false);
    try {
        application.onTime(t + timeSerial(0, 0, 9), "tickA", schedule: false);
    } catch (e) {
        debug.print("cancel", e.code);
    }
    // Its latest time passes during `Wait`: not called.
    application.onTime(t, "tickB", t);
    application.wait(now() + timeSerial(0, 0, 1));
    debug.print("wait", log);
    sleep(1500);
    debug.print("sleep", log);
    application.onTime(now(), "main.atEnd");
}

export function atEnd() {
    debug.print("end", log);
}

export function other() {
    const xl: object = createObject("Excel.Application");
    debug.print(xl.visible, xl.workbooks.count, xl.ready, xl.userControl);
    const b: object = xl.workbooks.open(thisWorkbook.fullName, 0, true);
    debug.print(b.name, b.readOnly, xl.workbooks.count, typeName(xl), typeName(b), b.worksheets(1).name);
    xl.run(`'${cStr(b.name)}'!main.setLog`, "x;");
    debug.print("there", xl.run("main.getLog"), "here", log);
    xl.run("main.later");
    application.wait(now() + timeSerial(0, 0, 2));
    debug.print("later", xl.run("main.getLog"));
    try {
        xl.run("main.noSuch");
    } catch (e) {
        debug.print("noSuch", e.code);
    }
    xl.quit();
    try {
        debug.print(b.name);
    } catch (e) {
        debug.print("quit", e.code);
    }
}

export function setLog(s: string) {
    log = s;
}

export function getLog(): string {
    return log;
}

export function later() {
    application.onTime(now(), "main.tickA");
}

export function leftOpen() {
    const xl: object = createObject("Excel.Application");
    debug.print(xl.workbooks.count);
}
"#,
    )
    .unwrap();
    let printed = |entry: &str| {
        let (code, out, err) = ras(&dir, &["run", entry, "--no-diff"]);
        assert_eq!(code, 0, "{out}{err}");
        (
            out.lines()
                .filter(|l| !l.starts_with("[ras]"))
                .map(String::from)
                .collect::<Vec<_>>(),
            err,
        )
    };
    let (out, _) = printed("order");
    assert_eq!(
        out,
        ["cancel 1004", "wait ", "sleep B;B;A;A;", "end B;B;A;A;"],
        "{out:?}"
    );
    let (out, _) = printed("other");
    assert_eq!(
        out,
        [
            "false 0 true false",
            "Book.xlsx true 1 Application Workbook Sheet1",
            "there x; here ",
            "later x;A;",
            "noSuch 1004",
            "quit -2147417848",
        ],
        "{out:?}"
    );
    // An Excel the program did not quit ends with it.
    let (out, err) = printed("leftOpen");
    assert_eq!(out, ["0"]);
    assert!(
        err.contains("Quit しなかった Excel を終了しました"),
        "{err}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// `GetObject` and the objects of this Excel passed to another one on the stand-in, as Excel 2021
/// does them: `GetObject(, "Excel.Application")` is the Excel that started the program (in
/// another Excel too), `GetObject(file)` the workbook open with that file or the file opened
/// with its window hidden (error 432 for no workbook), `GetObject("", class)` a new object; an
/// object passed to the other Excel's macro is called back in this one, and comes back as itself.
/// The other Excel's message boxes are answered as this one's, and its forms drawn by this
/// one's host.
#[test]
fn the_stand_in_gets_objects_and_passes_them_to_another_excel() {
    if !has_node() {
        return;
    }
    let dir = project("getobject", &mut sales(), &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"import { choose, answerDialog } from "dialog";

export function getting() {
    const a: object = getObject(className: "Excel.Application");
    debug.print(a == application, typeName(a), getObject(thisWorkbook.fullName) == thisWorkbook);
    const wb = workbooks.add();
    wb.worksheets(1).range("A1").value = "data";
    application.displayAlerts = false;
    wb.saveAs(thisWorkbook.path + "/data.xlsx");
    wb.close(false);
    const n = workbooks.count;
    const b: object = getObject(thisWorkbook.path + "/data.xlsx");
    debug.print(typeName(b), b.name, n, workbooks.count, b.windows(1).visible, application.activeWorkbook.name, b.worksheets(1).range("A1").value);
    debug.print(getObject(thisWorkbook.path + "/data.xlsx") == b, workbooks.count);
    for (const f of ["/nosuch.xlsx", "/src/main.ras", "/src"]) {
        try {
            getObject(thisWorkbook.path + f);
        } catch (e) {
            debug.print(f, e.code);
        }
    }
    try {
        getObject(className: "Word.Application");
    } catch (e) {
        debug.print("word", e.code);
    }
    try {
        getObject("");
    } catch (e) {
        debug.print("empty", e.code);
    }
    const d: object = getObject("", "Scripting.Dictionary");
    const x: object = getObject("", "Excel.Application");
    debug.print(typeName(d), x == application, x.visible, x.workbooks.count);
    x.quit();
}

export function passing() {
    const xl: object = createObject("Excel.Application");
    xl.workbooks.open(thisWorkbook.fullName, 0, true);
    const ws = thisWorkbook.worksheets(1);
    debug.print(xl.run("main.took", ws, ws.range("B2")));
    debug.print(ws.range("A1").value);
    const back: object = xl.run("main.giveBack", ws);
    debug.print(back == ws, typeName(back));
    const d: object = createObject("Scripting.Dictionary");
    debug.print(xl.run("main.countOf", d), d.count);
    const o = workbooks.add();
    application.displayAlerts = false;
    o.saveAs(thisWorkbook.path + "/other.xlsx");
    debug.print(xl.run("main.inOther", o.fullName));
    debug.print(xl.run("main.asking"));
    xl.run("main.answering", "別名");
    debug.print("choose", xl.run("main.choosing"));
    xl.quit();
}

export function took(ws: object, r: object): string {
    ws.range("A1").value = "set by other";
    return `${typeName(ws)} ${ws.name} ${typeName(r)} ${r.address()} ${ws.parent.name} ${ws.application == application}`;
}

export function giveBack(ws: object): object {
    return ws;
}

export function countOf(d: object): string {
    d.add("k", 1);
    return `${typeName(d)} ${d.count}`;
}

export function inOther(file: string): string {
    const a: object = getObject(className: "Excel.Application");
    const g: object = getObject(file);
    return `${a == application} ${a.workbooks.count} ${g.application == application} ${workbooks.count}`;
}

export function asking(): string {
    return `${msgBox("続けますか？", vbYesNo)}`;
}

export function answering(a: string) {
    answerDialog(a);
}

export function choosing(): int {
    return choose("保存しますか？", ["保存", "別名", "やめる"], title: "保存");
}

export function shown() {
    const xl: object = createObject("Excel.Application");
    xl.workbooks.open(thisWorkbook.fullName, 0, true);
    const r = xl.run("main.choosing");
    xl.quit();
    debug.print("shown", r);
}
"#,
    )
    .unwrap();
    let printed = |args: &[&str]| {
        let (code, out, err) = ras(&dir, args);
        assert_eq!(code, 0, "{out}{err}");
        out.lines()
            .filter(|l| !l.starts_with("[ras]"))
            .map(String::from)
            .collect::<Vec<_>>()
    };
    let out = printed(&["run", "getting", "--no-diff"]);
    assert_eq!(
        out,
        [
            "true Application true",
            "Workbook data.xlsx 1 2 false Book.xlsx data",
            "true 2",
            "/nosuch.xlsx 432",
            "/src/main.ras 432",
            "/src 432",
            "word 429",
            "empty 5",
            "Dictionary false false 0",
        ],
        "{out:?}"
    );
    let out = printed(&["run", "passing", "--no-diff", "--msgbox", "vbNo"]);
    assert_eq!(
        out,
        [
            "Worksheet Sheet1 Range $B$2 Book.xlsx false",
            "set by other",
            "true Worksheet",
            "Dictionary 1 1",
            "false 2 false 1",
            "[MsgBox] 続けますか？ → vbNo",
            "7",
            "choose 1",
        ],
        "{out:?}"
    );
    // The other Excel's modal form, drawn by this one's host (here a stand-in for VS Code's,
    // which presses the second button).
    let listener = std::net::TcpListener::bind("127.0.0.1:0").unwrap();
    let port = listener.local_addr().unwrap().port();
    let host = std::thread::spawn(move || {
        use std::io::{BufRead, Write};
        let (socket, _) = listener.accept().unwrap();
        let mut writer = socket.try_clone().unwrap();
        let mut seen = Vec::new();
        for line in std::io::BufReader::new(socket).lines() {
            let Ok(line) = line else { break };
            let msg: serde_json::Value = serde_json::from_str(&line).unwrap();
            let t = msg["t"].as_str().unwrap_or("").to_string();
            if t == "show" {
                seen.push(format!(
                    "show {} {}",
                    msg["id"].as_i64().unwrap_or(0) >= 1_000_000,
                    msg["modal"]
                ));
                writeln!(
                    writer,
                    "{}",
                    serde_json::json!({ "t": "click", "control": "btn2", "id": msg["id"] })
                )
                .unwrap();
            } else if t == "hide" {
                seen.push("hide".into());
                break;
            }
        }
        seen
    });
    let out = Command::new(env!("CARGO_BIN_EXE_ras"))
        .args(["run", "shown", "--no-diff"])
        .current_dir(&dir)
        .env_remove("RAS_NODE")
        .env("RAS_LANG", "ja")
        .env("RAS_BOOK_ADDON", addon())
        .env("RAS_FORM_HOST", port.to_string())
        .output()
        .unwrap();
    let text = String::from_utf8_lossy(&out.stdout).to_string();
    assert!(
        out.status.success(),
        "{text}{}",
        String::from_utf8_lossy(&out.stderr)
    );
    assert!(text.contains("shown 2"), "{text}");
    assert_eq!(host.join().unwrap(), ["show true true", "hide"]);
    // Without a host, the other Excel's modal form cannot be answered (as this one's).
    let (code, _, err) = ras(&dir, &["run", "shown", "--no-diff"]);
    assert_eq!(code, 1);
    assert!(err.contains("429"), "{err}");
    let _ = std::fs::remove_dir_all(&dir);
}

/// The run mode of the sheet preview (`ras-main.js --serve`) calls the macros `Application.OnTime`
/// asked for between the requests, and tells it by a reply of its own (`id` 0, `onTime`).
#[test]
fn the_run_mode_calls_on_time() {
    if !has_node() {
        return;
    }
    let dir = project("serve-ontime", &mut sales(), &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"export function schedule() {
    application.onTime(now() + timeSerial(0, 0, 1), "main.tick");
}

export function tick() {
    Sheet1.range("E1").value = "ticked";
    debug.print("tick");
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["build", "--target", "js"]);
    assert_eq!(code, 0, "{out}{err}");
    let mut child = Command::new("node")
        .arg(dir.join("build/debug/ras-main.js"))
        .arg("--serve")
        .arg(dir.join("snap"))
        .current_dir(&dir)
        .env("RAS_BOOK_ADDON", addon())
        .env("RAS_LANG", "ja")
        .stdin(std::process::Stdio::piped())
        .stdout(std::process::Stdio::piped())
        .stderr(std::process::Stdio::piped())
        .spawn()
        .expect("node");
    let mut stdin = child.stdin.take().unwrap();
    let stdout = child.stdout.take().unwrap();
    let (tx, rx) = std::sync::mpsc::channel();
    std::thread::spawn(move || {
        use std::io::BufRead;
        for line in std::io::BufReader::new(stdout).lines() {
            let Ok(line) = line else { break };
            if tx.send(line).is_err() {
                break;
            }
        }
    });
    {
        use std::io::Write;
        writeln!(stdin, r#"{{"id":1,"op":"start"}}"#).unwrap();
        writeln!(
            stdin,
            r#"{{"id":2,"op":"macro","sheet":"Sheet1","object":"","macro":"main.schedule"}}"#
        )
        .unwrap();
        stdin.flush().unwrap();
    }
    let mut seen = Vec::new();
    let mut pushed = None;
    while pushed.is_none() {
        let line = rx
            .recv_timeout(std::time::Duration::from_secs(15))
            .unwrap_or_else(|_| panic!("no reply of OnTime: {seen:?}"));
        match line.strip_prefix("\u{1e}RAS ") {
            Some(json) => {
                let reply = serde_json::from_str::<serde_json::Value>(json).unwrap();
                if reply["onTime"] == true {
                    pushed = Some(reply);
                } else {
                    seen.push(format!("reply {} {}", reply["id"], reply["ok"]));
                }
            }
            None if !line.starts_with("[ras]") => seen.push(line),
            None => {}
        }
    }
    drop(stdin);
    let _ = child.wait();
    assert_eq!(seen, ["reply 1 true", "reply 2 true", "tick"]);
    let reply = pushed.unwrap();
    assert_eq!(reply["id"], 0);
    assert_eq!(reply["ok"], true);
    // The workbook written for the panel has what the macro changed.
    let (code, dump, err) = ras(
        &dir,
        &["book", "dump", "snap/book-0.xlsx", "--sheet", "Sheet1"],
    );
    assert_eq!(code, 0, "{err}");
    assert!(dump.contains("ticked"), "{dump}");
    let _ = std::fs::remove_dir_all(&dir);
}

/// The published list of what the stand-in has (`docs/standin-members.md`) is what
/// `ras doc --stand-in` makes now: regenerate it with
/// `RAS_LANG=ja ras doc --stand-in > docs/standin-members.md` (and `en` → `docs/en/`).
#[test]
fn standin_list_is_up_to_date() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    for (lang, file) in [
        ("ja", "docs/standin-members.md"),
        ("en", "docs/en/standin-members.md"),
    ] {
        let out = Command::new(env!("CARGO_BIN_EXE_ras"))
            .args(["doc", "--stand-in"])
            .env("RAS_LANG", lang)
            .output()
            .unwrap();
        let made = String::from_utf8(out.stdout).unwrap();
        let saved = std::fs::read_to_string(root.join(file))
            .unwrap()
            .replace("\r\n", "\n");
        assert!(
            made == saved,
            "{file} is out of date: RAS_LANG={lang} ras doc --stand-in > {file}"
        );
    }
}

/// `ras book new`: a workbook from CSV / JSON with the sheets (names and code names) of the
/// project's workbook.
#[test]
fn book_new_makes_a_workbook_from_csv_and_json() {
    let mut book = sales();
    book.add_sheet(1, Some("マスタ")).unwrap();
    let dir = project("book-new", &mut book, &[]);
    std::fs::write(
        dir.join("s.csv"),
        "コード,数量,メモ\r\nA1,3,\"x,y\"\r\nB2,十二,\r\n",
    )
    .unwrap();
    std::fs::write(dir.join("m.json"), r#"[{"code":"A","price":100}]"#).unwrap();
    let (code, out, err) = ras(
        &dir,
        &[
            "book",
            "new",
            "test/fixtures/in.xlsx",
            "--sheet",
            "Sheet1=s.csv",
            "--sheet",
            "マスタ=m.json",
        ],
    );
    assert_eq!(code, 0, "{out}{err}");
    assert!(out.contains("Sheet1: s.csv から 3 行 × 3 列"), "{out}");
    let b = Book::open(&dir.join("test/fixtures/in.xlsx")).unwrap();
    assert_eq!(b.sheet_count(), 2);
    assert_eq!(b.sheet_name(1), Some("マスタ"));
    assert_eq!(b.code_name(1), Some("Sheet2".to_string()));
    let (_, dump, _) = ras(
        &dir,
        &["book", "dump", "test/fixtures/in.xlsx", "--sheet", "Sheet1"],
    );
    assert!(
        dump.contains("B2\t3") && dump.contains("C2\t\"x,y\"") && dump.contains("B3\t\"十二\""),
        "{dump}"
    );
    let (_, dump, _) = ras(
        &dir,
        &["book", "dump", "test/fixtures/in.xlsx", "--sheet", "マスタ"],
    );
    assert!(
        dump.contains("A1\t\"code\"") && dump.contains("B2\t100"),
        "{dump}"
    );
    // An existing file is kept without --force.
    let (code, _, err) = ras(&dir, &["book", "new", "test/fixtures/in.xlsx"]);
    assert_ne!(code, 0);
    assert!(err.contains("--force"), "{err}");
    let _ = std::fs::remove_dir_all(&dir);
}

/// The related location of a diagnostic: the first declaration of a name declared twice.
#[test]
fn diagnostics_have_related_locations() {
    let dir = project(
        "related",
        &mut sales(),
        &[("src/m.ras", "function dup() {}\nfunction dup() {}\n")],
    );
    let (code, out, _) = ras(&dir, &["check", "--message-format", "json"]);
    assert_eq!(code, 1);
    let v: serde_json::Value =
        serde_json::from_str(out.lines().find(|l| l.contains("E0101")).unwrap()).unwrap();
    assert_eq!(v["related"][0]["file"], "src/m.ras");
    assert_eq!(v["related"][0]["range"]["start"]["line"], 1);
    let (_, _, err) = ras(&dir, &["check"]);
    assert!(
        err.contains("= `dup` の最初の宣言: src/m.ras:1:10"),
        "{err}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// The drawing objects on the stand-in are where Excel puts them: from their anchors on the
/// widths of the columns and the heights of the rows as they are now (`Shape.Top`, ...,
/// `TopLeftCell`, `BottomRightCell`), as the cells are (`Range.Top`, ...).
#[test]
fn the_stand_in_places_shapes_on_the_rows_and_columns() {
    if !has_node() {
        return;
    }
    let dir = project("shape-places", &mut sales(), &[]);
    // A rectangle at B3 (10 px in, 5 px down), 100 × 50 px; a line from D2.
    let ops = r#"[{"op":"shape","sheet":"Sheet1","shape":"rect","at":"B3","dx":10,"dy":5,"width":100,"height":50},{"op":"shape","sheet":"Sheet1","shape":"line","at":"D2","width":40,"height":30}]"#;
    let (code, _, err) = ras(&dir, &["book", "edit", "Book.xlsx", "--op", ops]);
    assert_eq!(code, 0, "{err}");
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"export function go() {
    const ws = Sheet1;
    const s = ws.shapes(1);
    const at = (r: Excel.Range) => r.address(false, false);
    debug.print(s.left, s.top, s.width, s.height, at(s.topLeftCell), at(s.bottomRightCell));
    debug.print(ws.range("B3").left, ws.range("B3").top, ws.range("A1:B2").width, ws.range("A1:B2").height);
    // Taller rows and a wider column move it, as in Excel.
    ws.rows("1:2").rowHeight = 30;
    ws.columns(1).columnWidth = 20;
    debug.print(s.left, s.top, s.width, s.height, at(s.topLeftCell));
    // Where the program puts it.
    s.top = 0;
    s.left = ws.range("C1").left + 1;
    debug.print(s.top, at(s.topLeftCell), at(s.bottomRightCell));
    const line = ws.shapes(2);
    debug.print(line.left, line.top, at(line.topLeftCell));
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            // (The workbook's rows are 18.75 pt (25 px) high, its columns 54 pt (72 px) wide.)
            "61.5 41.25 75 37.5 B3 C5",
            "54 37.5 108 37.5",
            // Rows 1 and 2 of 30 pt, column A of 20 characters (165 px).
            "131.25 63.75 75 37.5 B3",
            "0 C1 D2",
            "231.75 30 D2",
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// `Range.AutoFit` on the stand-in and the `fit` edit of `ras book edit` without the grid fit the
/// same sizes: columns as wide as their text, rows as tall as their fonts; error 1004 for cells
/// that are not whole rows or columns, as in Excel. And `--op` warns that it does not change
/// the files of the project's sheets.
#[test]
fn rows_and_columns_fit_without_excel() {
    if !has_node() {
        return;
    }
    let dir = project("auto-fit", &mut sales(), &[]);
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"export function go() {
    const ws = Sheet1;
    ws.range("H2").value = "あいうえおかきくけこさしすせそ";
    ws.range("H3").font.size = 20;
    ws.range("H3").value = "x";
    ws.columns("H").autoFit();
    ws.range("H1:H5").rows.autoFit();
    debug.print(ws.columns("H").columnWidth > 25, ws.rows(3).rowHeight > ws.rows(2).rowHeight);
    try {
        ws.range("H1:H5").autoFit();
    } catch (e) {
        debug.print(e.code);
    }
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(printed, ["true true", "1004"], "{out}");
    // The same from the command line.
    let ops = r#"[{"op":"set","range":"H2","text":"あいうえおかきくけこさしすせそ"},{"op":"fit","range":"H:H"}]"#;
    let (code, _, err) = ras(
        &dir,
        &[
            "book",
            "edit",
            "Book.xlsx",
            "--sheet",
            "Sheet1",
            "--op",
            ops,
        ],
    );
    assert_eq!(code, 0, "{err}");
    let mut edited = Book::open(&dir.join("Book.xlsx")).unwrap();
    let Some(Val::Num(width)) = edited.format_of(0, at("H:H"), "columnwidth").unwrap() else {
        panic!("no width");
    };
    assert!(width > 25.0, "{width}");
    // A sheet added to the project's workbook by `--op`: told to use `ras sheet`, which makes
    // its file in objects/ too.
    let (code, _, err) = ras(
        &dir,
        &[
            "book",
            "edit",
            "--op",
            r#"{"op":"sheet","action":"add","sheet":"Sheet1","name":"New"}"#,
        ],
    );
    assert_eq!(code, 0, "{err}");
    assert!(err.contains("ras sheet"), "{err}");
    let _ = std::fs::remove_dir_all(&dir);
}

/// The lines of the drawing objects on the stand-in (`Shape.Line`, `HorizontalFlip`,
/// `VerticalFlip`, `Connector`) and their types as Excel gives them: a connector with the line
/// geometry is msoLine, a straight arrow connector an AutoShape (checked in Excel 2021).
#[test]
fn the_stand_in_reads_the_lines_of_shapes() {
    if !has_node() {
        return;
    }
    let dir = project("shape-lines", &mut sales(), &[]);
    let ops = r##"[{"op":"shape","sheet":"Sheet1","shape":"rect","at":"B3","width":100,"height":50},{"op":"object","sheet":"Sheet1","name":"正方形/長方形 1","line":"#FF0000","lineWidth":3},{"op":"shape","sheet":"Sheet1","shape":"line","at":"D2","width":40,"height":30},{"op":"shape","sheet":"Sheet1","shape":"arrow","at":"F2","width":40,"height":30},{"op":"shape","sheet":"Sheet1","shape":"textBox","at":"B8","width":60,"height":20,"text":"x"},{"op":"object","sheet":"Sheet1","name":"テキスト ボックス 4","line":null}]"##;
    let (code, _, err) = ras(&dir, &["book", "edit", "Book.xlsx", "--op", ops]);
    assert_eq!(code, 0, "{err}");
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"export function go() {
    for (const s of Sheet1.shapes) {
        const l = s.line;
        debug.print(`${s.type} ${s.connector} ${l.visible} ${l.dashStyle} ${l.weight} ${l.foreColor.rgb} ${l.beginArrowheadStyle} ${l.endArrowheadStyle} ${s.horizontalFlip} ${s.verticalFlip}`);
    }
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            // The red rectangle of 3 pt.
            "1 0 -1 1 3 255 1 1 0 0",
            // A line, and an arrow (an AutoShape) with its head at the end: the style's line (accent 1, 0.5 pt).
            "9 -1 -1 1 0.5 12874308 1 1 0 0",
            "1 -1 -1 1 0.5 12874308 1 2 0 0",
            // A text box without its line.
            "17 0 0 1 0.75 0 1 1 0 0",
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// The notes of the cells on the stand-in (`Range.AddComment`, `Comment`, `Worksheet.Comments`)
/// are written into the workbook it saves: `ras book dump` and `ras book view` show them.
#[test]
fn the_stand_in_writes_comments_as_notes() {
    if !has_node() {
        return;
    }
    let dir = project("comments", &mut sales(), &[]);
    // A note the workbook has (written by `ras book edit`): it stays.
    let ops = r#"[{"op":"note","sheet":"Sheet1","at":"E1","text":"前からある","author":"RAS"}]"#;
    let (code, _, err) = ras(&dir, &["book", "edit", "Book.xlsx", "--op", ops]);
    assert_eq!(code, 0, "{err}");
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"export function go() {
    const ws = Sheet1;
    ws.range("B2").addComment("在庫を確認");
    ws.range("A4").addComment("季節もの");
    ws.range("D1").addComment();
    debug.print(ws.range("B2").comment.text(), ws.range("B3").comment === null, ws.comments.count);
    ws.range("D1").comment.text("消す");
    ws.range("A4").comment.text("（秋）", 5);
    for (const c of ws.comments) {
        debug.print(c.parent.address(false, false), c.text());
    }
    ws.comments(1).delete();
    ws.range("A1:A9").clearComments();
    debug.print(ws.comments.count, ws.comments(1).text(), ws.comments(1).author, ws.comments.item(2).author === application.userName);
    try {
        ws.range("B2").addComment("二つ目");
    } catch (e) {
        debug.print("error", e.code);
    }
    ws.range("C5").addComment("合計");
    ws.range("C5").comment.visible = true;
    debug.print(ws.range("C5").comment.visible, ws.range("B2").comment.visible);
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            "在庫を確認 true 4",
            // By rows; a text put in at a character.
            "D1 消す",
            "E1 前からある",
            "B2 在庫を確認",
            "A4 季節もの（秋）",
            // The notes the program adds are by `Application.UserName`.
            "2 前からある RAS true",
            // Excel refuses a second note on a cell.
            "error 1004",
            "true false",
        ],
        "{out}"
    );
    let (code, dump, err) = ras(&dir, &["book", "dump", "build/debug/workbooks/Book.xlsx"]);
    assert_eq!(code, 0, "{err}");
    assert!(
        dump.contains(
            "     メモ: E1 \"前からある\"\n     メモ: B2 \"在庫を確認\"\n     メモ: C5 \"合計\"\n"
        ),
        "{dump}"
    );
    let (code, page, err) = ras(
        &dir,
        &[
            "book",
            "view",
            "build/debug/workbooks/Book.xlsx",
            "--stdout",
        ],
    );
    assert_eq!(code, 0, "{err}");
    let sheet = &view_data(&page)["sheets"][0];
    let notes = &sheet["notes"];
    assert_eq!(notes[1]["text"], "在庫を確認", "{notes}");
    assert_eq!(
        (notes[2]["r"].as_u64(), notes[2]["c"].as_u64()),
        (Some(4), Some(2)),
        "{notes}"
    );
    // The project's workbook has only the note it had.
    assert_eq!(
        Book::open(&dir.join("Book.xlsx"))
            .unwrap()
            .notes_of(0)
            .unwrap()
            .len(),
        1
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// `[[shared]]` (spec §15.2.1): the modules of a folder outside the project are built, run and
/// tested as files of `src/`, and their positions are told where the files are.
#[test]
fn shared_modules_run_and_are_tested() {
    if !has_node() {
        return;
    }
    let common = temp_dir("shared-common");
    std::fs::write(
        common.join("str.ras"),
        "export function twice(n: int): int {\n    return n * 2;\n}\n\nexport function outOfRange() {\n    const a: int[] = [1, 2];\n    debug.print(a[5]);\n}\n",
    )
    .unwrap();
    let dir = project(
        "shared",
        &mut sales(),
        &[
            (
                "src/report.ras",
                "import { twice } from \"src/common/str\";\n\nexport function fill() {\n    Sheet1.range(\"E1\").value = twice(21);\n}\n",
            ),
            (
                "test/str.test.ras",
                "import { twice } from \"src/common/str\";\n\ntest(\"twice\", () => {\n    expect(twice(2)).toBe(4);\n    expect(Str.twice(3)).toBe(7);\n});\n",
            ),
        ],
    );
    let folder = format!("../{}", common.file_name().unwrap().to_string_lossy());
    let toml = std::fs::read_to_string(dir.join("ras.toml")).unwrap();
    std::fs::write(
        dir.join("ras.toml"),
        format!("{toml}\n[[shared]]\npath = \"{folder}\"\ninto = \"src/common\"\n"),
    )
    .unwrap();

    let (code, out, err) = ras(&dir, &["run", "Report.fill"]);
    assert_eq!(code, 0, "{out}{err}");
    assert!(out.contains("E1"), "{out}");
    // An error in a shared module is at the file in the shared folder.
    let (code, _, err) = ras(&dir, &["run", "Str.outOfRange"]);
    assert_eq!(code, 1);
    assert!(err.contains(&format!("（{folder}/str.ras:7）")), "{err}");

    let (code, out, err) = ras(&dir, &["test"]);
    assert_eq!(code, 1, "{out}{err}");
    assert!(
        out.contains("toBe: 期待値 7、実際の値 6\n      at test/str.test.ras:5:"),
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&common);
}

/// `ras book grep`: the cells of every sheet that match, as the sheet preview's Find finds them.
#[test]
fn book_grep_finds_cells_in_every_sheet() {
    let mut book = sales();
    book.add_sheet(1, Some("売上 2026")).unwrap();
    book.set_values(1, at("B2"), &[vec![text("りんごジュース")]])
        .unwrap();
    let dir = project("grep", &mut book, &[]);

    let (code, out, err) = ras(&dir, &["book", "grep", "りんご"]);
    assert_eq!(code, 0, "{err}");
    assert_eq!(out, "Sheet1!A2\tりんご\n'売上 2026'!B2\tりんごジュース\n");
    assert!(err.contains("2 件（2 シート）"), "{err}");
    // The whole cell, wildcards, formulas and values.
    let (_, out, _) = ras(&dir, &["book", "grep", "りんご", "--whole"]);
    assert_eq!(out, "Sheet1!A2\tりんご\n");
    let (_, out, _) = ras(
        &dir,
        &["book", "grep", "*ジュース", "--whole", "--sheet", "2"],
    );
    assert_eq!(out, "'売上 2026'!B2\tりんごジュース\n");
    let (_, out, _) = ras(&dir, &["book", "grep", "sum("]);
    assert_eq!(out, "Sheet1!C5\t=SUM(C2:C4)\n");
    let (_, out, _) = ras(&dir, &["book", "grep", "500", "--look-in", "values"]);
    assert_eq!(out, "Sheet1!C3\t500\n");
    let (code, out, _) = ras(&dir, &["book", "grep", "500", "--format", "json"]);
    assert_eq!(code, 1);
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(v["found"], serde_json::json!([]));
    let (_, out, _) = ras(
        &dir,
        &["book", "grep", "SUM", "--match-case", "--format", "json"],
    );
    let v: serde_json::Value = serde_json::from_str(&out).unwrap();
    assert_eq!(
        v["found"][0],
        serde_json::json!({ "sheet": "Sheet1", "codeName": "Sheet1", "address": "C5", "row": 5, "column": 3, "text": "=SUM(C2:C4)" })
    );
    let (code, _, err) = ras(&dir, &["book", "grep", "sum", "--match-case"]);
    assert_eq!(code, 1);
    assert!(err.contains("「sum」は見つかりませんでした"), "{err}");
}

/// The links to other workbooks and the split window on the stand-in (roadmap 25): a workbook
/// saved by Excel 2021 with formulas that use two others (`ras-workbook/tests/data/links`). The
/// lines are what Excel 2021 gives for the same program.
#[test]
fn the_stand_in_breaks_changes_and_updates_links_and_splits_the_window() {
    if !has_node() {
        return;
    }
    let dir = project("links", &mut sales(), &[]);
    let data = Path::new(env!("CARGO_MANIFEST_DIR")).join("../ras-workbook/tests/data/links");
    for f in ["links.xlsx", "src.xlsx", "src2.xlsx"] {
        std::fs::copy(data.join(f), dir.join(f)).unwrap();
    }
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"export function go() {
    const wb = workbooks.open(projectDir() + "/links.xlsx");
    const s = wb.worksheets(1);
    debug.print(uBound(wb.linkSources(xlExcelLinks)), wb.linkInfo("src.xlsx", xlLinkInfoStatus), isError(wb.linkInfo("nope.xlsx", xlLinkInfoStatus)));
    debug.print(inStr(s.range("A2").formula, "[src.xlsx]Sheet1'!A1*2+1") > 0, s.range("A5").formula);
    try {
        wb.breakLink("nope.xlsx", xlLinkTypeExcelLinks);
    } catch (e) {
        debug.print("break", e.code);
    }
    try {
        wb.changeLink("nope.xlsx", "x.xlsx", xlLinkTypeExcelLinks);
    } catch (e) {
        debug.print("change", e.code, e.message);
    }
    wb.changeLink("src.xlsx", "src2.xlsx", xlLinkTypeExcelLinks);
    debug.print(uBound(wb.linkSources(xlExcelLinks)), s.range("A2").value, s.range("A4").value, s.range("A5").value, s.range("A7").value);
    wb.breakLink("src2.xlsx", xlLinkTypeExcelLinks);
    debug.print(s.range("A2").formula, s.range("A5").formula, uBound(wb.linkSources(xlExcelLinks)));

    s.activate();
    s.range("C4").select();
    const w = application.activeWindow;
    w.split = true;
    debug.print(w.split, w.splitRow, w.splitColumn, w.splitVertical, w.splitHorizontal, w.freezePanes);
    w.freezePanes = true;
    debug.print(w.freezePanes, w.splitRow, w.scrollRow);
    w.freezePanes = false;
    debug.print(w.split, w.splitRow, w.freezePanes);
    w.splitRow = 2.5;
    debug.print(w.splitRow, w.splitVertical);
    application.displayAlerts = false;
    wb.saveAs(projectDir() + "/out.xlsx", xlOpenXMLWorkbook);
    wb.close(false);
    const again = workbooks.open(projectDir() + "/out.xlsx");
    const w2 = again.windows(1);
    debug.print(w2.split, w2.splitRow, w2.splitColumn);
    w2.split = false;
    debug.print(w2.split, w2.splitRow);
    again.close(false);
}

function projectDir(): string {
    return thisWorkbook.path;
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let printed: Vec<&str> = out.lines().filter(|l| !l.starts_with("[ras]")).collect();
    assert_eq!(
        printed,
        [
            // Two links; not brought up to date since the workbook was opened (3); no such link.
            "2 3 true",
            // The formulas that use them, as Excel shows them while those workbooks are closed.
            "true =Ext",
            "break 1004",
            "change 1004 Workbook クラスの ChangeLink プロパティを取得できません。",
            // One link now, the values read from it: through a name, and a formula that uses
            // one that does.
            "1 201 105 100 401",
            // Broken: the formulas are their values; the name still refers to the link.
            "201 100 1",
            // Split above and to the left of C4: 3 rows of 18.75 pt, 2 columns of 54 pt.
            "true 3 2 56.25 108 false",
            "true 3 4",
            // Frozen at the split, and split there again.
            "true 3 false",
            // Within a row: the part of it, in whole pixels.
            "2.52 47.25",
            "true 2.52 2",
            "false 0",
        ],
        "{out}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// What the program adds, deletes and changes of the objects on the stand-in is saved with the
/// workbook, as Excel 2021 saves it: shapes and controls added (named and numbered as the
/// program has them), moved, renamed, hidden, given a macro, turned, put behind, deleted.
#[test]
fn the_stand_in_saves_the_objects_the_program_changed() {
    if !has_node() {
        return;
    }
    let dir = project("standin-save-objects", &mut sales(), &[]);
    let ops = r##"[{"op":"shape","sheet":"Sheet1","shape":"rect","at":"E2","text":"元"},{"op":"control","sheet":"Sheet1","control":"button","at":"G2","name":"Btn"},{"op":"control","sheet":"Sheet1","control":"checkBox","at":"G6","name":"Chk"}]"##;
    let (code, _, err) = ras(&dir, &["book", "edit", "Book.xlsx", "--op", ops]);
    assert_eq!(code, 0, "{err}");
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"export function go() {
    const ws = Sheet1;
    const r = ws.shapes.addShape(msoShapeRoundedRectangle, 10, 20, 100, 50);
    r.textFrame.characters().text = "足した";
    r.rotation = 90;
    r.onAction = "Module1.go";
    const old = ws.shapes.item("Rectangle 1");
    old.left = 300;
    old.visible = msoFalse;
    old.name = "動かした";
    const c = ws.shapes.addFormControl(xlCheckBox, 100, 130, 72, 24);
    c.name = "確認";
    c.controlFormat.value = xlOn;
    ws.shapes.item("Btn").delete();
    ws.shapes.item("Chk").visible = msoFalse;
    try {
        ws.shapes.item("Chk").rotation = 30;
    } catch (e) {
        debug.print("rotation", e.code);
    }
    r.zOrder(msoSendToBack);
    thisWorkbook.save();
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    assert!(out.contains("rotation -2147024809"), "{out}");
    let (code, dump, err) = ras(&dir, &["book", "dump", "build/debug/workbooks/Book.xlsx"]);
    assert_eq!(code, 0, "{err}");
    let objects: Vec<&str> = dump.lines().filter(|l| l.contains("「")).collect();
    // In the order they are drawn: the shape added sent to the back.
    let at = |name: &str| objects.iter().position(|l| l.contains(name));
    let added = at("「四角形: 角を丸くする 2」").unwrap_or_else(|| panic!("{dump}"));
    assert!(
        objects[added].contains("文字 \"足した\"") && objects[added].contains("マクロ Module1.go"),
        "{dump}"
    );
    let moved = at("「動かした」").unwrap_or_else(|| panic!("{dump}"));
    assert!(objects[moved].contains("非表示"), "{dump}");
    assert!(added < moved, "{dump}");
    assert!(at("「確認」").is_some(), "{dump}");
    assert!(at("「Chk」").is_some(), "{dump}");
    assert!(at("「Btn」").is_none(), "{dump}");
    let _ = std::fs::remove_dir_all(&dir);
}

/// What the program changes of the objects of a group (`GroupItems`) is saved in the group, as
/// Excel 2021 saves it: moved, given a text and a name, deleted.
#[test]
fn the_stand_in_saves_the_objects_of_a_group() {
    if !has_node() {
        return;
    }
    let dir = project("standin-save-group", &mut sales(), &[]);
    let ops = r#"[{"op":"shape","sheet":"Sheet1","shape":"rect","at":"E2"}]"#;
    let (code, _, err) = ras(&dir, &["book", "edit", "Book.xlsx", "--op", ops]);
    assert_eq!(code, 0, "{err}");
    // The shape made a group of three rectangles (100 px square at the top left).
    let file = dir.join("Book.xlsx");
    let bytes = std::fs::read(&file).unwrap();
    let mut pack = ras_ovba::package::Package::open(bytes).unwrap();
    let part = pack
        .names()
        .iter()
        .find(|n| n.starts_with("xl/drawings/drawing") && n.ends_with(".xml"))
        .unwrap()
        .clone();
    let sp = |id: u32, name: &str, x: u32| {
        format!(
            r#"<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{id}" name="{name}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="{x}" y="0"/><a:ext cx="317500" cy="317500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ja-JP"/></a:p></xdr:txBody></xdr:sp>"#
        )
    };
    let doc = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="952500" cy="952500"/><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="4" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/><a:chOff x="0" y="0"/><a:chExt cx="952500" cy="952500"/></a:xfrm></xdr:grpSpPr>{}{}{}</xdr:grpSp><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>"#,
        sp(5, "Rect A", 0),
        sp(6, "Rect B", 317500),
        sp(7, "Rect C", 635000)
    );
    let replace = std::collections::BTreeMap::from([(part.clone(), doc.into_bytes())]);
    let bytes = pack.rewrite(&replace, &Default::default(), &[]).unwrap();
    std::fs::write(&file, bytes).unwrap();
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"export function go() {
    const g = Sheet1.shapes.item("G");
    g.groupItems.item(1).top = 30;
    const b = g.groupItems.item(2);
    b.textFrame.characters().text = "中";
    b.name = "真ん中";
    g.groupItems.item(3).delete();
    debug.print("count", g.groupItems.count);
    thisWorkbook.save();
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    assert!(out.contains("count 2"), "{out}");
    let saved = std::fs::read(dir.join("build/debug/workbooks/Book.xlsx")).unwrap();
    let mut pack = ras_ovba::package::Package::open(saved).unwrap();
    let (d, _) = pack.read_text(&part).unwrap().unwrap();
    // (30 pt: 40 px.)
    assert!(d.contains(r#"<a:off x="0" y="381000"/>"#), "{d}");
    assert!(
        d.contains(r#"name="真ん中""#) && d.contains("<a:t>中</a:t>"),
        "{d}"
    );
    assert!(!d.contains("Rect C") && d.contains("Rect A"), "{d}");
    let _ = std::fs::remove_dir_all(&dir);
}

/// What the program changes of the caption and the value of an ActiveX control is saved with
/// the workbook (in the control's data), as Excel 2021 saves it.
#[test]
fn the_stand_in_saves_the_captions_and_values_of_activex_controls() {
    if !has_node() {
        return;
    }
    let dir = project("standin-save-activex", &mut sales(), &[]);
    let ops = r#"[{"op":"activeX","sheet":"Sheet1","control":"checkBox","at":"F2","name":"CheckBox1","text":"確認"},{"op":"activeX","sheet":"Sheet1","control":"textBox","at":"F4","name":"TextBox1"},{"op":"activeX","sheet":"Sheet1","control":"spinButton","at":"F8","name":"SpinButton1"},{"op":"activeX","sheet":"Sheet1","control":"commandButton","at":"F10","name":"CommandButton1","text":"押す"}]"#;
    let (code, _, err) = ras(&dir, &["book", "edit", "Book.xlsx", "--op", ops]);
    assert_eq!(code, 0, "{err}");
    std::fs::create_dir_all(dir.join("src")).unwrap();
    std::fs::write(
        dir.join("src/main.ras"),
        r#"export function go() {
    const ws = Sheet1;
    ws.CheckBox1.caption = "同意する";
    ws.CheckBox1.value = true;
    ws.TextBox1.text = "入力";
    ws.SpinButton1.value = 7;
    ws.CommandButton1.caption = "実行";
    thisWorkbook.save();
}
"#,
    )
    .unwrap();
    let (code, out, err) = ras(&dir, &["run", "go", "--no-diff"]);
    assert_eq!(code, 0, "{out}{err}");
    let saved = std::fs::read(dir.join("build/debug/workbooks/Book.xlsx")).unwrap();
    let state = ras_workbook::view::controls_state(&saved, &["Sheet1".to_string()]);
    let of = |name: &str| {
        state["Sheet1"]
            .as_array()
            .unwrap()
            .iter()
            .find(|c| c["name"] == name)
            .unwrap_or_else(|| panic!("{state}"))
            .clone()
    };
    let check = of("CheckBox1");
    assert_eq!(
        (check["caption"].as_str(), check["value"].as_str()),
        (Some("同意する"), Some("1")),
        "{state}"
    );
    assert_eq!(of("TextBox1")["value"].as_str(), Some("入力"), "{state}");
    assert_eq!(of("SpinButton1")["position"].as_f64(), Some(7.0), "{state}");
    assert_eq!(
        of("CommandButton1")["caption"].as_str(),
        Some("実行"),
        "{state}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

#[test]
fn run_tells_circular_references_and_iterates() {
    if !has_node() {
        return;
    }
    let dir = project(
        "circular",
        &mut sales(),
        &[(
            "src/loops.ras",
            r#"export function loops() {
    const ws = Sheet1;
    debug.print("none", ws.circularReference == null);
    ws.range("E2").formula = "=F2+1";
    ws.range("F2").formula = "=E2+1";
    debug.print("loop", ws.circularReference.address, ws.range("E2").value);
    application.iteration = true;
    application.maxIterations = 3;
    debug.print("iterating", ws.circularReference == null, ws.range("E2").value);
    application.iteration = false;
    ws.range("F2").value = 1;
    debug.print("broken", ws.circularReference == null, ws.range("E2").value);
}
"#,
        )],
    );
    let (code, out, err) = ras(&dir, &["run", "Loops.loops"]);
    assert_eq!(code, 0, "{out}{err}");
    assert!(out.contains("none true\n"), "{out}");
    assert!(out.contains("loop $E$2 0\n"), "{out}");
    assert!(out.contains("iterating true "), "{out}");
    assert!(out.contains("broken true 2\n"), "{out}");
}

#[test]
fn book_replay_plays_a_recording_again_and_checks_it() {
    let dir = temp_dir("replay");
    sales().save(&dir.join("Book.xlsx")).unwrap();
    std::fs::write(
        dir.join("Book.edits.jsonl"),
        [
            r#"{"ras":"edits","version":1,"workbook":"Book.xlsx"}"#,
            r#"{"edit":{"op":"set","sheet":"Sheet1","range":"B2","text":"4"}}"#,
            r#"{"edit":[{"op":"insert","sheet":"Sheet1","range":"2:2"},{"op":"set","sheet":"Sheet1","range":"A2","text":"いちご"}]}"#,
            r#"{"edit":{"op":"sheet","action":"rename","sheet":"Sheet1","name":"売上"}}"#,
            r#"{"undo":true}"#,
            r#"{"redo":true}"#,
            "",
        ]
        .join("\n"),
    )
    .unwrap();
    // The workbook the recording names, beside it; checked, nothing written.
    let (code, out, err) = ras(&dir, &["book", "replay", "Book.edits.jsonl", "--check"]);
    assert_eq!(code, 0, "{out}{err}");
    assert!(out.contains("5 手順を行い直しました"), "{out}");
    assert!(
        out.contains("どの手順の後も、編集をファイルに行ったブックと同じです"),
        "{out}"
    );
    assert!(!dir.join("build").exists());
    let (code, out, err) = ras(
        &dir,
        &["book", "replay", "Book.edits.jsonl", "-o", "out.xlsx"],
    );
    assert_eq!(code, 0, "{out}{err}");
    let mut b = Book::open(&dir.join("out.xlsx")).unwrap();
    assert_eq!(b.sheet_name(0), Some("売上"));
    assert_eq!(
        b.get(0, at("A2:C3"), ras_workbook::book::Read::Value)
            .unwrap(),
        vec![
            vec![text("いちご"), Val::Empty, Val::Empty],
            vec![text("りんご"), Val::Num(4.0), Val::Num(400.0)],
        ]
    );
    // The project's workbook is untouched.
    assert_eq!(
        Book::open(&dir.join("Book.xlsx")).unwrap().sheet_name(0),
        Some("Sheet1")
    );
    // A step that cannot be made names its line.
    std::fs::write(dir.join("bad.edits.jsonl"), "{\"undo\":true}\n").unwrap();
    let (code, _, err) = ras(
        &dir,
        &["book", "replay", "bad.edits.jsonl", "Book.xlsx", "--check"],
    );
    assert_ne!(code, 0);
    assert!(err.contains("1 行目"), "{err}");
    // What the macros changed (as RAS on web records it): the workbook they left, by the parts
    // of its file; told as `ras book diff` tells it, and the steps after it made on it.
    use ras_workbook::patch::{apply, parse_ops, record};
    let base = std::fs::read(dir.join("Book.xlsx")).unwrap();
    let ops = |j: &str| parse_ops(&serde_json::from_str(j).unwrap(), Some("Sheet1")).unwrap();
    let typed = r#"{"op":"set","sheet":"Sheet1","range":"B2","text":"4"}"#;
    let page = apply(&base, &ops(typed)).unwrap();
    let page = apply(
        &page,
        &ops(r#"{"op":"set","sheet":"Sheet1","range":"E1","text":"マクロ"}"#),
    )
    .unwrap();
    let now = record::own_strings(
        &Book::open_bytes_as(&page, false)
            .unwrap()
            .to_bytes()
            .unwrap(),
    )
    .unwrap();
    let step = record::book_step(&record::written(&base).unwrap(), &now)
        .unwrap()
        .unwrap();
    std::fs::write(
        dir.join("macros.edits.jsonl"),
        [
            record::header(Some("Book.xlsx")),
            format!("{{\"edit\":{typed}}}"),
            step.line(),
            r#"{"edit":{"op":"set","sheet":"Sheet1","range":"E2","text":"=E1&\"!\""}}"#.to_string(),
            String::new(),
        ]
        .join("\n"),
    )
    .unwrap();
    let (code, out, err) = ras(
        &dir,
        &[
            "book",
            "replay",
            "macros.edits.jsonl",
            "--check",
            "-o",
            "macros.xlsx",
        ],
    );
    assert_eq!(code, 0, "{out}{err}");
    assert!(
        out.contains("手順 2（3 行目）: マクロが変えたもの"),
        "{out}"
    );
    assert!(out.contains("E1"), "{out}");
    assert!(err.is_empty(), "{err}");
    let mut b = Book::open(&dir.join("macros.xlsx")).unwrap();
    assert_eq!(
        b.get(0, at("E1:E2"), ras_workbook::book::Read::Value)
            .unwrap(),
        vec![vec![text("マクロ")], vec![text("マクロ!")]]
    );
    // Played on another workbook: the file of the step is not made.
    sales().save(&dir.join("Other.xlsx")).unwrap();
    let other = apply(
        &std::fs::read(dir.join("Other.xlsx")).unwrap(),
        &ops(r#"{"op":"sheet","action":"add","sheet":"Sheet1","name":"More"}"#),
    )
    .unwrap();
    std::fs::write(dir.join("Other.xlsx"), other).unwrap();
    let (code, _, err) = ras(
        &dir,
        &["book", "replay", "macros.edits.jsonl", "Other.xlsx"],
    );
    assert_ne!(code, 0);
    assert!(err.contains("3 行目"), "{err}");
}

/// A workbook with hand-written standard modules, and hand-written code in the modules of
/// its sheet and of the workbook.
fn vba_book(modules: &[(&str, &str)], documents: &[(&str, &str)]) -> Vec<u8> {
    vba_book_with_classes(modules, &[], documents)
}

/// [`vba_book`] with class modules too (`classes`: their name and their code after the
/// `Attribute` lines).
fn vba_book_with_classes(
    modules: &[(&str, &str)],
    classes: &[(&str, &str)],
    documents: &[(&str, &str)],
) -> Vec<u8> {
    let book = ras_ovba::create_workbook(ras_ovba::BookKind::Xlsm, &["Sheet1"]);
    let class = |name: &str, code: &str| {
        ras_ovba::VbaModule {
        name: name.to_string(),
        kind: ras_ovba::ModuleKind::Class,
        source: format!(
            "Attribute VB_Name = \"{name}\"\r\nAttribute VB_GlobalNameSpace = False\r\nAttribute VB_Creatable = False\r\nAttribute VB_PredeclaredId = False\r\nAttribute VB_Exposed = False\r\n{}",
            code.replace('\n', "\r\n")
        ),
    }
    };
    let req = ras_ovba::PackRequest {
        book: "Book.xlsm".into(),
        output: Some("Book.xlsm".into()),
        modules: modules
            .iter()
            .map(|(name, code)| ras_ovba::VbaModule {
                name: name.to_string(),
                kind: ras_ovba::ModuleKind::Standard,
                source: format!(
                    "Attribute VB_Name = \"{name}\"\r\n{}",
                    code.replace('\n', "\r\n")
                ),
            })
            .chain(classes.iter().map(|(name, code)| class(name, code)))
            .collect(),
        document_code: documents
            .iter()
            .map(|(name, code)| ras_ovba::DocumentCode {
                code_name: name.to_string(),
                code: code.replace('\n', "\r\n"),
            })
            .collect(),
        ..Default::default()
    };
    ras_ovba::pack_bytes(&req, book).unwrap().0
}

#[test]
fn run_vba_converts_the_vba_of_a_workbook_and_runs_it() {
    if !has_node() {
        return;
    }
    let dir = temp_dir("run-vba");
    let book = vba_book(
        &[
        (
            "Report",
            "Option Explicit\n\nPublic Sub Main()\n    Dim ws As Worksheet, i As Long, total As Double\n    Dim dict As Object, data As Variant, key As Variant\n    Set ws = ThisWorkbook.Worksheets(\"Sheet1\")\n    For i = 1 To 4\n        ws.Cells(i, 1).Value = \"K\" & (i Mod 2)\n        ws.Cells(i, 2) = i * 1.5\n    Next i\n    Set dict = CreateObject(\"Scripting.Dictionary\")\n    data = ws.Range(\"A1:B4\").Value\n    For i = LBound(data, 1) To UBound(data, 1)\n        dict(data(i, 1)) = dict(data(i, 1)) + data(i, 2)\n        total = total + data(i, 2)\n    Next i\n    For Each key In dict.Keys\n        Debug.Print key & \"=\" & dict(key)\n    Next key\n    Debug.Print \"total \" & Twice(total)\nEnd Sub\n\nPublic Sub Quits()\n    Debug.Print \"before\"\n    End\n    Debug.Print \"after\"\nEnd Sub\n",
        ),
        (
            "Util",
            "Public Function Twice(ByVal x As Double) As Double\n    Twice = x * 2\nEnd Function\n",
        ),
        ],
        &[
            (
                "Sheet1",
                "Private Sub Worksheet_Change(ByVal Target As Range)\n    If Target.Address = \"$D$1\" Then Range(\"E1\").Value = Twice(Target.Value)\nEnd Sub\n",
            ),
            (
                "ThisWorkbook",
                "Private Sub Workbook_Open()\n    Debug.Print \"opened \" & Me.Name\nEnd Sub\n",
            ),
        ],
    );
    std::fs::write(dir.join("Legacy.xlsm"), &book).unwrap();
    let out_dir = dir.join("converted");
    let out_arg = out_dir.to_str().unwrap();

    let (code, out, err) = ras(
        &dir,
        &[
            "run",
            "--vba",
            "Legacy.xlsm",
            "--vba-dir",
            out_arg,
            "Report.Main",
        ],
    );
    assert_eq!(code, 0, "{out}{err}");
    assert!(out.contains("K1=6\nK0=9\ntotal 30\n"), "{out}");
    assert!(out.contains("  B4\t（空） → 6"), "{out}");
    assert!(
        err.contains("プロシージャ 5 個（うち一部が動かないもの 0 個、動かないもの 0 個）"),
        "{err}"
    );
    // The workbook itself is not written, and the project is where it was asked for.
    assert_eq!(std::fs::read(dir.join("Legacy.xlsm")).unwrap(), book);
    assert!(out_dir.join("src/Report.ras").is_file());
    assert!(!dir.join("ras.toml").exists());

    // The event procedures of the sheet and of the workbook are its handlers.
    let (code, out, err) = ras(
        &dir,
        &[
            "run",
            "--vba",
            "Legacy.xlsm",
            "--vba-dir",
            out_arg,
            "--event",
            "open",
            "--event",
            "enter:Sheet1!D1=21",
        ],
    );
    assert_eq!(code, 0, "{out}{err}");
    assert!(out.contains("opened Legacy.xlsm\n"), "{out}");
    assert!(out.contains("  E1\t（空） → 42"), "{out}");

    // What could not be converted raises an error where it stands; what precedes it has run.
    let (code, out, err) = ras(
        &dir,
        &[
            "run",
            "--vba",
            "Legacy.xlsm",
            "--vba-dir",
            out_arg,
            "Report.Quits",
        ],
    );
    // `End` ends the whole program: quietly, nothing after it.
    assert_eq!(code, 0, "{out}{err}");
    assert!(out.contains("before\n"), "{out}");
    assert!(!out.contains("after\n"), "{out}");
    let _ = std::fs::remove_dir_all(&dir);
}

/// `ras run --vba` runs what the blocks of RAS cannot say (spec §14.10.12): a `GoTo` in any
/// direction and into a block, `GoSub` / `Return`, `On … GoTo`, `On Error` with `Resume`.
#[test]
fn run_vba_runs_jumps_and_error_handlers() {
    if !has_node() {
        return;
    }
    let dir = temp_dir("run-vba-jumps");
    let module = r#"Option Explicit
Option Base 1

#If Mac Then
Private Const PLATFORM As String = "mac"
#Else
Private Const PLATFORM As String = "win"
#End If

Private Totals(3) As Long

Public Sub Jumps()
    Dim i As Long, n As Long, s As String
Again:
    n = n + 1
    If n < 3 Then GoTo Again
    Debug.Print "n="; n
    For i = 1 To 5
        If i Mod 2 = 0 Then GoTo NextI
        s = s & i
NextI:
    Next i
    Debug.Print s
    For i = 1 To 5
        If i = 2 Then GoTo Skip
        If i = 4 Then Exit For
        s = s & "-" & i
Skip:
        s = s & "."
    Next i
    Debug.Print s
    GoTo Inside
    If n > 100 Then
        Debug.Print "never"
Inside:
        Debug.Print "inside"
    End If
    GoSub Hello
    GoSub Hello
    On n GoTo L1, L2, L3
    Debug.Print "no"
L1: Debug.Print "L1"
L2: Debug.Print "L2"
L3: Debug.Print "L3"
    Totals(3) = 7
    Debug.Print PLATFORM; LBound(Totals); Totals(3)
    Debug.Print Year(#3/5/2024#)
    Exit Sub
Hello:
    Debug.Print "hello"
    Return
End Sub

Public Function SafeDiv(ByVal a As Double, ByVal b As Double) As Double
    On Error GoTo Failed
    SafeDiv = a / b
Done:
    Debug.Print "cleanup"
    Exit Function
Failed:
    Debug.Print "error "; Err.Number
    SafeDiv = -1
    Resume Done
End Function

Public Sub Errors()
    Dim x As Double, k As Long, tries As Long
    Debug.Print SafeDiv(6, 3)
    Debug.Print SafeDiv(1, 0)
    On Error Resume Next
    x = 1 / k
    If Err.Number <> 0 Then Debug.Print "skipped "; Err.Number
    On Error GoTo 0
    On Error GoTo Failed
    x = 1 / k
    Debug.Print "after Resume Next"
    k = 2
    x = 8 / (k - 2 + tries)
    Debug.Print "x="; x
    x = 1 / (k - 2)
    Debug.Print "not reached"
    Exit Sub
Failed:
    Debug.Print "handler "; Err.Number
    If k = 0 Then
        Resume Next
    ElseIf tries = 0 Then
        tries = 4
        Resume
    Else
        Resume Fin
    End If
Fin:
    Debug.Print "fin"
    On Error GoTo 0
    x = 1 / (k - 2)
End Sub
"#;
    let book = vba_book(&[("Legacy", module)], &[]);
    std::fs::write(dir.join("Legacy.xlsm"), &book).unwrap();
    let out_dir = dir.join("converted");
    let out_arg = out_dir.to_str().unwrap();
    let run = |entry: &str| {
        ras(
            &dir,
            &["run", "--vba", "Legacy.xlsm", "--vba-dir", out_arg, entry],
        )
    };

    let (code, out, err) = run("Legacy.Jumps");
    assert_eq!(code, 0, "{out}{err}");
    assert!(
        err.contains("プロシージャ 3 個（うち一部が動かないもの 0 個、動かないもの 0 個）"),
        "{err}"
    );
    assert!(
        out.contains("n= 3 \n135\n135-1..-3.\ninside\nhello\nhello\nL3\nwin 1  7 \n 2024 \n"),
        "{out}"
    );
    assert!(!out.contains("never") && !out.contains("no\n"), "{out}");

    // The error that no handler takes ends the run with its number, after the rest ran.
    let (code, out, err) = run("Legacy.Errors");
    assert_ne!(code, 0, "{out}{err}");
    assert!(
        out.contains(
            "cleanup\n 2 \nerror  11 \ncleanup\n-1 \nskipped  11 \nhandler  11 \nafter Resume Next\nhandler  11 \nx= 2 \nhandler  11 \nfin\n"
        ),
        "{out}"
    );
    assert!(!out.contains("not reached"), "{out}");
    assert!(format!("{out}{err}").contains("11"), "{out}{err}");

    // A procedure without such statements stays blocks; one with them is a state machine.
    let text = std::fs::read_to_string(out_dir.join("src/Legacy.ras")).unwrap();
    assert!(text.contains("switch (pc) {"), "{text}");
    assert!(
        text.contains("    try {\n        result = a / b;\n    } catch (e) {"),
        "{text}"
    );
    let _ = std::fs::remove_dir_all(&dir);
}

/// The VBA of `tools/standin-check/vba` (what `Check-StandIn.ps1 -Only vba` runs in Excel)
/// run by `ras run --vba` prints what `expected.txt` says Excel prints (spec §14.10.12), to
/// the spaces that `Debug.Print` puts around numbers and in its columns.
#[test]
fn run_vba_prints_what_excel_prints() {
    if !has_node() {
        return;
    }
    let here = PathBuf::from(env!("CARGO_MANIFEST_DIR")).join("../../tools/standin-check/vba");
    let mut modules: Vec<(String, String)> = Vec::new();
    let mut names: Vec<_> = std::fs::read_dir(&here)
        .unwrap()
        .map(|e| e.unwrap().path())
        .filter(|p| p.extension().is_some_and(|e| e == "bas" || e == "cls"))
        .collect();
    names.sort();
    let mut classes: Vec<(String, String)> = Vec::new();
    for p in names {
        let text = std::fs::read_to_string(&p).unwrap().replace("\r\n", "\n");
        // (A class module: without its `VERSION … END` header and its `Attribute` lines.)
        let class = p.extension().is_some_and(|e| e == "cls");
        let body = text
            .lines()
            .skip_while(|l| class && !l.starts_with("Attribute"))
            .filter(|l| !l.starts_with("Attribute"))
            .map(|l| format!("{l}\n"))
            .collect::<String>();
        let name = p.file_stem().unwrap().to_string_lossy().to_string();
        if class {
            classes.push((name, body));
        } else {
            modules.push((name, body));
        }
    }
    let refs: Vec<(&str, &str)> = modules
        .iter()
        .map(|(n, b)| (n.as_str(), b.as_str()))
        .collect();
    let class_refs: Vec<(&str, &str)> = classes
        .iter()
        .map(|(n, b)| (n.as_str(), b.as_str()))
        .collect();
    let dir = temp_dir("run-vba-excel");
    std::fs::write(
        dir.join("Book.xlsm"),
        vba_book_with_classes(&refs, &class_refs, &[]),
    )
    .unwrap();
    let out_dir = dir.join("converted");
    let expected = std::fs::read_to_string(here.join("expected.txt")).unwrap();
    let mut entries: Vec<(String, Vec<String>)> = Vec::new();
    for line in expected.lines().filter(|l| !l.starts_with('#')) {
        match line.strip_prefix("== ") {
            Some(entry) => entries.push((entry.to_string(), Vec::new())),
            None => entries.last_mut().unwrap().1.push(line.to_string()),
        }
    }
    let known: Vec<(String, usize)> = std::fs::read_to_string(here.join("known.txt"))
        .unwrap()
        .lines()
        .filter(|l| !l.starts_with('#') && !l.trim().is_empty())
        .map(|l| {
            let mut parts = l.split_whitespace();
            let entry = parts.next().unwrap().to_string();
            (entry, parts.next().unwrap().parse().unwrap())
        })
        .collect();
    let mut wrong = Vec::new();
    for (entry, want) in &entries {
        let (_, out, err) = ras(
            &dir,
            &[
                "run",
                "--vba",
                "Book.xlsm",
                "--vba-dir",
                out_dir.to_str().unwrap(),
                "--json",
                entry,
            ],
        );
        let report: serde_json::Value = match serde_json::from_str(&out) {
            Ok(r) => r,
            Err(_) => {
                wrong.push(format!("{entry}: {out}{err}"));
                continue;
            }
        };
        let mut got: Vec<String> = report["printed"]
            .as_array()
            .map(|a| {
                a.iter()
                    .flat_map(|l| l.as_str().unwrap_or_default().split('\n'))
                    .map(str::to_string)
                    .collect()
            })
            .unwrap_or_default();
        if let Some(code) = report["error"]["code"].as_i64() {
            got.push(format!("error {code}"));
        }
        let same = got.len() == want.len()
            && got
                .iter()
                .zip(want)
                .enumerate()
                .all(|(i, (a, b))| a == b || known.contains(&(entry.clone(), i + 1)));
        if !same {
            wrong.push(format!(
                "{entry}\n  want: {want:?}\n  got:  {got:?}\n  {}",
                report["error"]
            ));
        }
    }
    assert!(wrong.is_empty(), "{}", wrong.join("\n"));
    let _ = std::fs::remove_dir_all(&dir);
}
