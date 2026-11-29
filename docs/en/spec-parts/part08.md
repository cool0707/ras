### 14.12 Testing (`ras test`) (added in v0.9)

Test RAS programs automatically without launching Excel. Tests are written in the same form as vitest / Jest (`describe` / `test` / `expect`) and run on the same JavaScript runtime as debug runs (§14.10) with the Excel stand-in (§14.10.8). The goal is identical results on Mac, Linux, Windows without Excel, and CI.

#### 14.12.1 Principles

* **No tests in the main source:** Tests go in `*.test.ras` files under `test/` (§14.12.2). You cannot write tests in `src/` modules (the equivalent of vitest's in-source testing).
* **Not included in the workbook:** Test files and test helpers are not included in the output of `ras build` / `ras pack` / `ras sync` / `ras watch`. `ras check` and the LSP type-check and lint them.
* **Statically enumerable:** `describe` / `test` can be written only at the top level of a file and inside `describe`, and their names must be string literals (§14.12.3). The compiler and the LSP can obtain the list of tests (names, positions, nesting) without running them.
* **Excel stand-in by default:** Even on Windows with Excel installed, tests run on the Excel stand-in by default (so that results do not depend on the environment). To run against the real Excel, specify `--excel` (§14.12.7).
* **Not a verification of the VBA build:** As with debug runs, optimizations (§8–§10.4) are not applied. For differences in semantics, see §14.10.4 and §14.10.5; for differences between the stand-in and Excel, see §14.10.8.

#### 14.12.2 Files

| Path | Contents |
|---|---|
| `test/**/*.test.ras` | Test files. Each file is one test suite |
| `test/**/*.ras` (other than `.test.ras`) | Helper modules for tests. They can be `import`ed from test files and can use the test API (§14.12.4–§14.12.6) |
| `test/fixtures/` | Location for workbooks (`.xlsx` / `.xlsm`) and text files that tests load (a convention; `useWorkbook` in §14.12.5 accepts any path relative to the project root) |
| `build/test/` | JavaScript and source maps output by `ras test`, and the workbooks of failed tests (§14.12.8). Recreated on every run |

* **Referring to the code under test:** Test files `import` and use the `export`ed items of the modules in `src/` and `forms/` (`import { lastRow } from "src/report";`; the path is relative to the project folder; see §12.1.3). Functions that are not `export`ed cannot be called. Globals such as sheet code names (`Sheet1`) and `thisWorkbook` can be used just as in ordinary modules.
* **No references in the opposite direction:** Importing a file under `test/` from a module in `src/` / `forms/` is an error (`E0701`).
* **Changing the location:** `include` in `[test]` of `ras.toml` changes the patterns treated as test files (§14.12.9). Every file that matches `include` is treated as part of the tests (not included in the build).

#### 14.12.3 What can be written in a test file

Only the following can be written at the top level of a test file.

* `import`
* Declarations of functions, classes, structs, enums, and type aliases (`export` is unnecessary; adding it has no effect)
* `const` / `let` declarations (to share values between hooks (§14.12.4) and tests)
* Call statements of `describe` / `test` (`it`) / `beforeAll` / `afterAll` / `beforeEach` / `afterEach`

In the body (lambda) of a `describe`, only `const` / `let` declarations and call statements of `describe` / `test` / hooks can be written. Any other statement (`ws.cells(1, 1).value = 1;`, `for`, etc.) is an error (`E0702`). Put setup code in a hook or in the body of a test.

* The first argument (the name) of `describe` / `test` must be a string literal (`E0703`). Template strings and variables cannot be used.
* The table of `test.each` / `describe.each` (§14.12.4) can be any expression. If it is an array literal, the list (LSP, `--list`) shows a name for each case. For any other expression, the cases are not known until the tests run, so the list shows only one name template.
* `@macro` / `@init` / `@udf` / `@on` / `@ribbon`, and `Main` made of top-level statements (§12.4), cannot be written (`E0704`). Extension methods can be used if you declare them in a helper module and `import` them.
* The bodies of tests and hooks are ordinary lambdas (§4) and can capture and read/write a `let` in a `describe`.

```typescript
// test/report.test.ras
import { rebuildReport, lastRow } from "src/report";

describe("lastRow", () => {
    beforeEach(() => useWorkbook("test/fixtures/sales.xlsx"));

    test("returns the last row of the data", () => {
        expect(Sheet1.lastRow()).toBe(120);
    });

    test.each([[1, 120], [3, 98]])("last row of column %i is %i", (col: int, want: int) => {
        expect(Sheet1.lastRow(col)).toBe(want);
    });
});

describe("rebuildReport", () => {
    let last: int;

    beforeAll(() => {
        useWorkbook("test/fixtures/sales.xlsx");
        last = Sheet1.lastRow();
    });

    test("writes twice the row number in column C", () => {
        rebuildReport();
        expect(Sheet1.cells(2, 3).value).toBe(4);
        expect(Sheet1.cells(last, 3).value).toBe(last * 2);
    });

    test("does not raise an error on an empty sheet", () => {
        Sheet1.cells.clearContents();
        expect(() => rebuildReport()).not.toThrow();
    });
});
```

#### 14.12.4 Test declarations and hooks

In test files and test helper modules, the following names can be used without `import` (from the bundled type definitions `ras:test`; they are not available in other modules). If the user declares the same name, that declaration takes precedence.

| API | Description |
|---|---|
| `describe(name, body)` | Groups tests. Can be nested. A test's name is the `describe` names joined with ` > ` (`lastRow > returns the last row of the data`) |
| `test(name, body, options?)` / `it(...)` | Declares a test. `body` is a lambda with no arguments. `options` is `{ timeout: int }` (milliseconds) |
| `test.skip` / `describe.skip` | Not run (the result is "skipped") |
| `test.only` / `describe.only` | Run only the items marked `only` in that file. With `--ci` (§14.12.7), the presence of `only` is an error (to prevent forgetting to remove it) |
| `test.todo(name)` | A planned test with no body (the result is "todo") |
| `test.each(table)(name, body)` / `describe.each(...)` | Creates a test for each row of the table. If a row is a tuple or array, its elements are passed as the arguments of `body`; if it is a struct, the struct is passed as a single argument. The name can contain `%s` (stringified), `%i` / `%d` (integer), `%f` (real number), `%%`, and `$fieldName` (for struct rows) |
| `beforeAll(fn)` / `afterAll(fn)` | Run once before the first test and after the last test of that `describe` (the file, at the top level) |
| `beforeEach(fn)` / `afterEach(fn)` | Run before and after each test in that `describe`. `beforeEach` runs starting from the outermost, and `afterEach` starting from the innermost |

* **Execution order:** Tests in a file run one at a time in the order written (not in parallel). Files may run in parallel (the results do not change because of the isolation in §14.12.6). `--sequence` (§14.12.7) runs one file at a time.
* **Hook failures:** If `beforeAll` fails, all tests in that `describe` fail (their bodies are not run). If `beforeEach` fails, the body of that test is not run and the test fails; `afterEach` still runs.
* **Timeout:** The default is 10 seconds per test (`timeout-ms` in `[test]`). When exceeded, the test fails and the run of that file is aborted (the remaining tests fail). Because JavaScript execution cannot be stopped midway, the whole process is terminated.
* **No `async`:** Test bodies run synchronously. `sleep` / `waitUntil` and `DoEvents` behave as in debug runs.

#### 14.12.5 Workbooks and test isolation

* **A new runtime per file:** Each test file runs in a new runtime (module variables, `@init`, application state, Excel stand-in). Module initialization and `@init` run once, before the first use of a module under test in that file (same as §14.10.2). Within the same file, module variables persist across tests (same as vitest).
* **The workbook is restored for each test:** At the start of each test, the state of the workbooks (open workbooks, all cells, formats, names, sheets, selection, calculation mode, the range being copied) is restored to the state at the point when all `beforeAll` hooks enclosing that test have finished. Then `beforeEach` runs. Changes made by a test or its `beforeEach` do not carry over to the next test. Setup done in `beforeAll` (such as writing cells) is included in the state at the start of each test.
* **Default workbook:** The `workbook` in `ras.toml` (§15.2). If there is no `workbook`, a blank workbook with one sheet is used.
* **`useWorkbook(path: string): Excel.Workbook`:** Replaces the project's workbook with the contents of the workbook at `path` (relative to the project root). The workbook's code names (`Sheet1`, etc.) remain those of the project's workbook and are mapped to the sheets of the workbook at `path` (mapped in sheet order; if the workbook at `path` has more sheets, the rest can be referenced by name only). It can be called from `beforeAll` / `beforeEach` / a test body. The original file is not modified.
* **`Workbooks.Open`:** `Workbooks.Open` called from a test loads the file as in debug runs and does not modify the original file (§14.10.8). Workbooks opened this way are also returned to the closed state at the start of each test (those opened in `beforeAll` remain open).
* **File system:** Reads and writes through `Scripting.FileSystemObject` go to the real file system (they are not restored). Files that a test writes should be placed in `tempDir(): string` (an empty folder created for each test and deleted after the test ends).
* **Events:** `@on` handlers for workbooks and sheets are invoked in response to the test's operations, as in debug runs (§14.10.8). An error not caught by a handler does not stop execution in a debug run, but in a test it fails that test (set `event-errors = "ignore"` in `[test]` to not stop).

#### 14.12.6 `expect` and replacements (mocks)

**`expect(actual)`** provides the following assertions (matchers). Adding `.not` inverts the assertion. On failure, the test stops and the expected and actual values are shown (a diff for arrays and structs).

| Matcher | Assertion |
|---|---|
| `toBe(expected)` | Same comparison as RAS `==` (numbers are compared by value across types, strings are case-sensitive, objects by identity (`Is`)) |
| `toEqual(expected)` | Compares arrays, structs, tuples, and `Map`s element by element. A 2-D array from `Range.value` can be compared with an array literal (`[[1, 2], [3, 4]]`) |
| `toBeCloseTo(expected, digits = 2)` | The absolute difference between `actual` and `expected` is less than `10 ^ -digits / 2` |
| `toBeGreaterThan` / `toBeGreaterThanOrEqual` / `toBeLessThan` / `toBeLessThanOrEqual` | Ordering of numbers, dates, and strings |
| `toBeTruthy()` / `toBeFalsy()` | Same judgment as a RAS conditional expression |
| `toBeEmpty()` | `Empty` (the value of an empty cell) |
| `toBeNothing()` | `Nothing` |
| `toContain(item)` | An array element, or a substring of a string |
| `toHaveLength(n)` | The length of an array or string |
| `toMatch(pattern: string)` | The string matches the regular expression (`VBScript.RegExp` syntax) |
| `toThrow(expected?)` | `actual` is a lambda with no arguments. Succeeds if running it raises an error. If `expected` is an integer, it narrows by error number; if a string, by a string contained in the description |

* The type of `expect` is `expect<T>(actual: T)`, and the expected value of `toBe` / `toEqual` must be of a type assignable to `T` (otherwise a type error). When `actual` is `any`, any value is accepted.
* A matcher failure is not caught by `try` / `catch` (§5) (even if you `catch` it inside a test, it is always reported as a failure).

**Replacing dialogs and external calls:** Things whose responses are fixed in debug runs (§14.10.8) can be replaced from a test. The replacements are undone when the test ends (if set in `beforeEach`, they apply to all tests in that `describe`).

| API | Description |
|---|---|
| `mockMsgBox(handler)` | Calls `handler(prompt, buttons, title)` instead of `msgBox` and returns its return value (`vbYes`, etc.). If omitted, `vbOK` |
| `mockInputBox(handler)` | Calls `handler(prompt, title, defaultValue)` instead of `inputBox` and `application.inputBox` |
| `mockGetOpenFilename(handler)` / `mockGetSaveAsFilename(handler)` | Calls `handler(...)` instead of the file selection dialog (return `false` to cancel) |
| `mockRun(macroName, handler)` | Calls `handler(...args)` instead of `application.run(macroName, ...)` (a call to hand-written VBA) |
| `mockCreateObject(progId, factory)` | Makes `createObject(progId)` / `new` use the object returned by `factory()` (replaces a COM object that the stand-in lacks with a RAS class that has the same members) |

* A replaced function keeps a record of its calls (`const m = mockMsgBox(...); expect(m.calls.length).toBe(1); expect(m.calls[0].prompt).toContain("Done");`).
* A dialog that is not replaced gives the same response as in debug runs (§14.10.8) and is shown as a warning in the test result (with `--ci`, it fails the test).
* **Output:** `printed(): string[]` returns the lines that `debug.print` output during that test. The output of `debug.print` is shown in the result only when the test fails.

#### 14.12.7 `ras test`

```sh
ras test                          # run all tests
ras test test/report.test.ras     # specify a file
ras test -t "lastRow"             # filter by a string contained in the name (describe > test)
ras test --list                   # list the tests without running them
ras test --reporter json          # output results as JSON (for editors and AI agents)
ras test --watch                  # watch for changes and re-run the affected test files
```

| Option | Description |
|---|---|
| `[<file>...]` | Test files (or folders) to run. If omitted, all files matching `include` |
| `-t, --name <text>` | Run only the tests whose full name contains `text` (filtering by a `describe` name selects all tests in it) |
| `--list` | Lists the tests (does not run them, per §14.12.3). Combined with `--reporter json`, it outputs a tree of files, names, positions (line, column), and nesting |
| `--reporter <pretty\|json\|junit>` | Output format. The default is `pretty`. `json` is JSON Lines with one event per line (file start, test result, overall summary); `junit` is JUnit XML |
| `--watch` | When the source changes, re-runs the test files that (transitively) `import` the changed modules |
| `--excel` | Runs against the real Excel instead of the Excel stand-in (Windows only, §14.10.3). The target workbooks are copied to `build/test/workbooks/` and opened; at the start of each test they are copied again and reopened (slow). The original workbooks are not opened |
| `--ci` | Makes `test.only` and dialogs that are not replaced into errors |
| `--sequence` | Runs test files one at a time |
| `--bail <n>` | Aborts when the number of failures reaches `n` |

* **Exit code:** 0 if everything succeeds (including skipped and todo), 1 if there are failures, 2 if the tests could not be run, for example because of a compile error.
* **Compilation:** Before the tests, the same checks as `ras check` are performed, and if there are errors the tests are not run. The same applies to type errors in test files.
* **Failure display:** Shows the test's name, the failed matcher (expected value, actual value, diff) or the run-time error (VBA error number and description), the `.ras` location (source map, §14.10.2), the output of `debug.print`, and the path of that test's workbook (§14.12.8).

The test result event of `--reporter json` has the following form.

```json
{"type":"test","file":"test/report.test.ras","name":["rebuildReport","writes twice the row number in column C"],
 "line":21,"status":"failed","durationMs":38,
 "failure":{"kind":"expect","matcher":"toBe","expected":"240","actual":"0",
            "location":{"file":"test/report.test.ras","line":24,"column":9}},
 "printed":[],"workbook":"build/test/workbooks/report.test/rebuildReport > writes twice the row number in column C.xlsx"}
```

* `status` is `passed` / `failed` / `skipped` / `todo`. `failure.kind` is `expect` (a matcher failure) / `error` (a run-time error; has `code`, `description`, and `location`) / `timeout` / `hook` (a hook failure).

#### 14.12.8 Workbooks of failed tests

* For a failed test, the workbooks at the moment of failure (the project's workbook and the workbooks opened by the test) are saved to `build/test/workbooks/<test file name>/<test full name>.xlsx` (the saving method and limitations are the same as in §14.10.8; the VBA project is not included). You can check what the test wrote with Excel or other tools.
* With `save-workbooks = "always"` in `[test]`, the workbooks of passed tests are also saved. With `"never"`, nothing is saved.
* Characters that cannot be used in file names (such as the `>` in `> `) are replaced with `_` (`rebuildReport _ writes twice the row number in column C.xlsx`). Other workbooks opened by the test are saved as `<test full name> - <workbook name>.xlsx`.

#### 14.12.9 `[test]` in `ras.toml`

```toml
[test]
include = ["test/**/*.test.ras"]   # patterns for test files (relative to the project root)
timeout-ms = 10000                 # timeout per test
excel = "standIn"                  # "standIn" (default) / "com" (same as --excel)
save-workbooks = "failed"          # "failed" (default) / "always" / "never"
event-errors = "fail"              # "fail" (default) / "ignore" (§14.12.5)
```

#### 14.12.10 Editor

* **CodeLens:** Shows "▶ Run Test | Debug" above `test` / `describe`. "Debug" runs that test with breakpoints and stepping, the same as a debug run (§14.10) (including `beforeAll` / `beforeEach`).
* **Test Explorer:** The VS Code extension shows the result of `ras test --list --reporter json` in VS Code's Test Explorer (Testing API) and reflects run results (`--reporter json`). It shows a message (expected and actual values) at the location of the failed matcher.
* **Completion and types:** In test files, the test API (§14.12.4–§14.12.6) appears in completion and quick info. It does not appear in modules in `src/`.
* **Test generation:** Above each `export`ed function of a module in `src/` (one that has a body and is not `@on` / `@init`), "Generate Test" is shown (in the VS Code extension, as a CodeLens and the command `RAS: Generate Test` (for the function at the cursor); in the playground, as a line above the function in the editor). Activating it adds a test skeleton for that function to the test file `test/<module key>.test.ras` (`test/util/str.test.ras` for `src/util/str.ras`) and opens the line of the added test. The language server command is `ras.generateTest` (argument `{ uri, name }` or `{ uri, position }`; the result is `{ uri, path, created, edits, line }`), and the playground's wasm function is `generateTest(input, path, name)`.
  * **Skeleton:** One `test` inside `describe("<function name>")`. The arguments (excluding optional ones and rest arguments) become `const`s with type annotations, given placeholder values suited to their types (integer `0`, real number `0.0`, string `""`, `boolean` `false`, date `dateSerial(2000, 1, 1)`, array `[]`, `Map` `new Map<K, V>()`, struct a literal with the non-optional fields, tuple a literal of its elements, enum its first member, function type a lambda returning a placeholder value, `Excel.Worksheet` the code name of the workbook's first sheet (`thisWorkbook.worksheets(1)` if there is no workbook), `Excel.Range` its `range("A1")`, `Excel.Workbook` `thisWorkbook`, other objects `null`), and then the function is called. For an extension method, the `this` argument becomes `target` and it is called as `target.f(...)`. The return value is compared with a placeholder value using a matcher suited to its type (`toBeCloseTo` for real numbers, `toEqual` for arrays, structs, and `Map`s, `not.toBeNothing` for objects, `toBe("")` for `any` / `cellValue`, `toBe` otherwise). For a function with no return value, a comment after the call gives an example of checking a cell value. For a function with arguments, `test.todo("boundary values (…)")` is also added. The skeleton passes the type check and can be run as is (rewrite the placeholder values into the expected values before use).
  * **`import`:** Imports the function and the types (enums, structs, classes) of the `src/` module used in annotations. For types that are not `export`ed, no annotation is written and inference is left to the compiler.
  * **Existing test file:** If the file exists, the names are added to an existing `import { … }` from the same module (if there is none, an `import` is written on the line after the last `import`, and if there is no `import`, at the top). If a top-level `describe("<function name>", () => { … })` exists, the new test is added at the end of its body; otherwise a new `describe` is added at the end of the file. If there is unsaved editor content, it is added to that.

#### 14.12.11 Limitations

* A VBA build (running tests as real VBA) is not provided. Verifying code that has gone through optimizations (bulk transfer, inlining, etc.) is still done on a real machine, as before.
* There is no snapshot testing (`toMatchSnapshot`), no module mocking (replacing functions of an `import`ed module), and no parallel execution of tests (within a file).
* Showing a user form (`frmInput.show()`) is an error (445) in tests. An `export function` in a form's code-behind can be called.
* With `--excel`, the handling of events raised by Excel (those caused by user actions) and of dialogs is the same as in debug runs (§14.10.6), and the `mock*` replacements apply only to `msgBox` and the like called from RAS (they do not apply to dialogs shown by hand-written VBA).

### 14.13 Running from the CLI (`ras run`)

Performs a debug run (§14.10) without VS Code. Use it when you can work only through the CLI, as an AI agent does, or for one-off checks that are hard to turn into tests.

```sh
ras run Report.rebuildReport              # run and show the result
ras run rebuildReport --json              # output the result as JSON (the module name can be omitted if it is unambiguous)
ras run --list                            # list the functions that can be run
ras run ask --msgbox vbYes --inputbox "2026/4"
```

* **Execution:** Outputs JavaScript for debugging to `build/debug/` (same as `ras build --target js`) and runs `ras-main.js` on a JavaScript runtime. Excel operations always go to the Excel stand-in (§14.10.8), even on Windows.
* **Runtime:** Searched for in the order: the environment variable `RAS_NODE`, `node` on the PATH, the VS Code executable (run as Node with `ELECTRON_RUN_AS_NODE`). The Excel stand-in add-on is searched for in the order: the environment variable `RAS_BOOK_ADDON`, `ras_book.node` in the same folder as `ras`. The same applies to `ras test`.
* **What is shown:** The `debug.print` lines (shown during execution), the dialogs that were shown and their responses, run-time errors (VBA error number, description, and `.ras` location), and the diff of changed cells (same format as `diff` in §14.14; it compares the loaded file with the workbook saved in `build/debug/workbooks/`). `--no-diff` suppresses the diff.
* **Dialog responses:** Specify `--msgbox <vbYes etc.>`, `--inputbox <string>`, `--open-file <path>`, and `--save-file <path>` (`false` to cancel) in the order the dialogs appear. An unspecified `msgBox` returns `vbOK` and an unspecified `inputBox` returns the default value (cancel if there is none), and this is shown. A file selection dialog with no response is error 445.
* **Replacements:** `--replace-run <macro name>=<module name.function name>` calls a project function instead of the hand-written VBA called with `application.run` (and the hand-written functions declared in `types/*.d.ras`). `--replace-object <ProgID>=<module name.class name>` uses an instance of a project class (or, if a function is specified, its return value) instead of the COM object created with `createObject` / `new`. This is the same mechanism as `mockRun` / `mockCreateObject` in tests (§14.12.6). If the specified function or class does not exist, an error occurs at the time it is called.
* **Specifying in debug runs:** In VS Code debug runs (§14.10), the same things are written in `answers` of `launch.json`: `{ "msgBox": ["vbYes"], "inputBox": ["2026/4"], "openFile": [], "saveFile": [], "run": { "Legacy": "Mocks.legacy" }, "createObject": { "ADODB.Connection": "Mocks.FakeConnection" } }`. Dialogs with no specified response are shown and answered as before. When connected to a real Excel, this also applies to `msgBox` / `inputBox` / `application.run` / `createObject` called from RAS (it does not apply to dialogs shown by hand-written VBA).
* **`--view`:** Creates an HTML file that shows the workbook after the run as a grid in `build/view/<workbook name>.html` (the `view` of §14.14; changed cells are highlighted).
* **`--json`:** Outputs a single object with `entry`, `ok`, `printed` (the `debug.print` lines), `dialogs` (`kind`, `prompt`, `answer`, `answered`), `error` (`code`, `description`, `source`, `file`, `line`), `eventErrors`, `notes`, and `workbooks` (`name`, `file`, `source`, `diff`).
* **Exit code:** 0 if it ends normally, 1 if it ends with a run-time error, 2 if it could not be run, for example because of a compile error.
