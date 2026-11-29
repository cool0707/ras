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

