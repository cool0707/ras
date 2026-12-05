import assert from "node:assert/strict";
import { test } from "node:test";
import { moduleFileNameError, newModuleSource, sharedFolders } from "../src/moduleNames";
import {
	INIT_MAIN_EN,
	INIT_MAIN_JA,
	isNewProjectFolder,
	localizeInitMain,
	localizeInitToml,
	projectBookName,
	projectCodepage,
	setWorkbook,
	workbookFileNameError,
} from "../src/newProjectFiles";

test("an empty folder, or one with only hidden entries and workbooks, is where a project starts", () => {
	assert.equal(isNewProjectFolder([]), true);
	assert.equal(isNewProjectFolder([".git", ".vscode"]), true);
	assert.equal(isNewProjectFolder(["売上.xlsx", "Tool.XLSM", "~$Tool.xlsm", ".git"]), true);
	assert.equal(isNewProjectFolder(["README.md"]), false);
	assert.equal(isNewProjectFolder(["src", "Book.xlsm"]), false);
});

test("the new workbook is named after the folder", () => {
	assert.equal(projectBookName("売上集計"), "売上集計.xlsm");
	assert.equal(projectBookName(""), "Book.xlsm");
	assert.equal(projectBookName(".hidden"), "Book.xlsm");
});

test("only macro-enabled workbook names are accepted", () => {
	assert.equal(workbookFileNameError("Book.xlsm"), undefined);
	assert.equal(workbookFileNameError("Tool.xlam"), undefined);
	assert.notEqual(workbookFileNameError("Book.xlsx"), undefined);
	assert.notEqual(workbookFileNameError("sub/Book.xlsm"), undefined);
	assert.notEqual(workbookFileNameError(""), undefined);
});

test("the workbook line of ras.toml is set in place of the one ras init comments out", () => {
	const init = '[project]\nname = "x"\n# workbook = "Book.xlsm"    # `ras pack` / 同期の対象ブック\n\n[target]\nhost = "excel"\n';
	assert.equal(setWorkbook(init, "売上.xlsm"), '[project]\nname = "x"\nworkbook = "売上.xlsm"\n\n[target]\nhost = "excel"\n');
	assert.equal(setWorkbook('[project]\nname = "x"\n', "B.xlsm"), '[project]\nworkbook = "B.xlsm"\nname = "x"\n');
});

test("workbook name errors are in English for an English UI", () => {
	assert.equal(workbookFileNameError("", false), "Enter a name.");
	assert.match(workbookFileNameError("Book.xlsx", false) ?? "", /^Use the extension \.xlsm/);
	assert.equal(workbookFileNameError("Book.xlsx"), "拡張子は .xlsm（マクロ有効ブック）か .xlam（アドイン）にしてください。");
	assert.equal(workbookFileNameError("Book.xlsm", false), undefined);
});

test("a new project of an English UI uses code page 1252 and English comments", () => {
	const init =
		'[project]\nname = "x"\nworkbook = "Book.xlsm"\n\n[target]\nhost = "excel"\nvba6 = true             # VBA6（32bit Office 2007 以前）用の Declare も出力\ncodepage = 932\n\n[build]\nopt-level = 1           # 0: 展開なし / 1: ループ内自動展開 / 2: 積極的\nerl = true              # 行番号付与（エラー位置を RAS のソース行で表示）\n';
	assert.equal(localizeInitToml(init, true), init);
	const en = localizeInitToml(init, false);
	assert.match(en, /^codepage = 1252$/m);
	assert.doesNotMatch(en, /932/);
	assert.doesNotMatch(en, /[぀-ヿ一-鿿]/);
	assert.match(en, /^vba6 = true {13}# also emit the Declare statements for VBA6/m);
	// Already English (a localized `ras init`): unchanged.
	assert.equal(localizeInitToml(en, false), en);
	// No code page: added to [target], or a [target] is added.
	assert.equal(localizeInitToml('[target]\nhost = "excel"\n', false), '[target]\ncodepage = 1252\nhost = "excel"\n');
	assert.equal(localizeInitToml('[project]\nname = "x"\n', false), '[project]\nname = "x"\n\n[target]\ncodepage = 1252\n');
	assert.equal(projectCodepage(true), 932);
	assert.equal(projectCodepage(false), 1252);
});

test("the sample main.ras of an English UI has an English comment", () => {
	assert.equal(localizeInitMain(INIT_MAIN_JA, true), INIT_MAIN_JA);
	assert.equal(localizeInitMain(INIT_MAIN_JA, false), INIT_MAIN_EN);
	assert.equal(localizeInitMain(INIT_MAIN_JA.replace(/\n/g, "\r\n"), false), INIT_MAIN_EN);
	assert.doesNotMatch(INIT_MAIN_EN, /[぀-ヿ一-鿿]/);
	// A file the user changed stays as it is.
	assert.equal(localizeInitMain("export function main() {}\n", false), "export function main() {}\n");
});

test("a new standard module of an English UI", () => {
	assert.equal(moduleFileNameError(""), "名前を入力してください。");
	assert.equal(moduleFileNameError("", false), "Enter a name.");
	assert.equal(moduleFileNameError("a b", false), "Enter a name made of letters, digits, _ and - only.");
	assert.equal(moduleFileNameError("ok_1", false), undefined);
	assert.match(newModuleSource("StrUtil"), /^\/\/ 標準モジュール StrUtil。/);
	const en = newModuleSource("StrUtil", false);
	assert.match(en, /^\/\/ Standard module StrUtil\. /);
	assert.doesNotMatch(en, /[぀-ヿ一-鿿]/);
});

test("the shared folders are read from ras.toml", () => {
	const toml = [
		"[project]",
		'name = "A"',
		"path = \"not/shared\"",
		"",
		"[[shared]]",
		'path = "../common"',
		"",
		"[[ shared ]]  # the form's modules",
		"into = \"src/form2e\"",
		"path = '..\\form2e'",
		"",
		"[test]",
		'path = "x"',
	].join("\n");
	assert.deepEqual(sharedFolders(toml), ["../common", "..\\form2e"]);
	assert.deepEqual(sharedFolders("[project]\nname = \"A\"\n"), []);
});
