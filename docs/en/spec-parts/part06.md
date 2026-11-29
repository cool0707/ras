### 14.10 Debug execution (JavaScript runtime)

An execution path separate from VBA, for setting breakpoints, stepping, and inspecting variables in VS Code. It converts RAS source to JavaScript and runs it on Node.js, performing only the Excel operations through COM against a real Excel. In environments without Excel (macOS, Linux, Windows without Excel installed), it runs against a compatibility layer that loads the project's workbook (§14.10.8).

#### 14.10.1 Policy

* **No custom debugger:** The output is CommonJS modules and Source Maps (v3), and the debugger itself is VS Code's built-in JavaScript debugger (js-debug), used as is.
* **Runs as written:** Inline expansion, loop fusion, bulk transfer, and automatic `DoEvents` insertion (§8 to §10.4) are not applied. One RAS statement corresponds to one JavaScript statement, and local variable names are kept as they are.
* **Not a replacement for the VBA build:** The semantics match the VBA build (§14.10.4), but execution timing, post-optimization behavior, and calls initiated by Excel are not reproduced (§14.10.5). The location of an error that occurred on a real machine is still identified with `Erl` and the source map (§14.8), as before.

#### 14.10.2 Output (`ras build --target js`)

The following files are written to `build/debug/` (recreated on every build).

| File | Contents |
|---|---|
| `<module>.js` / `<module>.js.map` | The JavaScript and Source Map for each module. Mapping is per statement, and `sources` is a relative path to the `.ras` file. Only modules of the standard library (`<stdlib>/…`; there is no file on disk) have the source text in `sourcesContent` |
| `@forms/<form name>.js` / `.js.map` | A form's code-behind (`forms/<form name>.ras`). §14.10.7 |
| `ras-runtime.js` | The runtime (`$rt`). Numeric conversion, overflow checks, string functions, error objects, VBA standard functions, and access to Excel |
| `ras-forms.js` | The user form runtime (MSForms objects and events, communication with the host that displays forms). §14.10.7 |
| `ras-scripting.js` | `Scripting.FileSystemObject`, `Scripting.Dictionary`, `VBScript.RegExp`, and `ADODB.Stream` for when COM is unavailable. §14.10.5 |
| `ras-excel.js` | The Excel compatibility layer (objects such as `Application`, `Workbook`, `Worksheet`, and `Range`, plus workbook and sheet events). Used when Excel is unavailable. §14.10.8 |
| `ras-main.js` | The launcher. Run it with `node --enable-source-maps build/debug/ras-main.js <module name.function name>` (`--list` prints the runnable functions as JSON) |
| `ras-debug.json` | The list of runnable functions and the list of forms (read by the VS Code extension) |

What can be run is top-level functions callable without arguments, `Main` (top-level statements), and forms (`<form name>.show` displays the form; §14.10.7). Before running, module initialization and the `@init` function are executed once (the same as VBA's `RAS_EnsureInit`).

#### 14.10.3 Connecting to Excel

* The runtime calls `IDispatch` with late binding through the Node addon `ras_com.node` (`crates/ras-com`, Windows only). The generated code explicitly distinguishes property get, property set, and method call, as in `$rt.get(obj, "Value")` / `$rt.put(...)` / `$rt.call(obj, "Cells", [r, 3])`.
* The target is decided by the same rules as §14.3: it looks up `workbook` from `ras.toml` in the ROT and connects to the Excel instance that has it open. If it is not open, it is opened in a running Excel. If Excel is not running, the workbook is opened the same way as a double-click (`ShellExecute`), and it waits up to 60 seconds for it to appear in the ROT. An automation Excel started with `CreateObject("Excel.Application")` is not used (access to the VBA project and the like differs from a normal launch, and an instance left over after a run cannot be synced or used with "Run in Excel"). If `workbook` is not specified, the active workbook is used.
* Some ways of opening do not register in the ROT (an `.xlam` loaded as an add-in, and a workbook in a OneDrive / SharePoint sync folder whose `FullName` is a URL). So before `Workbooks.Open`, it looks up `Workbooks(<file name>)` directly in the connected Excel, and uses it if it is the same workbook (the full path matches, or `FullName` is a URL). If a different workbook with the same name is open, it fails with an error rather than waiting for an Excel dialog.
* `ThisWorkbook` resolves to that workbook, a sheet code name (such as `Sheet1`) to the sheet whose `CodeName` matches, and other globals (`activeSheet`, `range(...)`, and so on) to members of `Application`. Members are called with the spelling in the type library (COM name resolution is case-insensitive).
* If Excel rejects a call because it is editing a cell or showing a modal dialog (`RPC_E_CALL_REJECTED` and the like), it retries with backoff for up to 60 seconds. Notification while waiting is described in §14.10.6.
* If the Excel process is gone (`RPC_S_SERVER_UNAVAILABLE` / `RPC_E_DISCONNECTED` and the like), it raises an error saying the connection was lost.
* Value mapping: `Empty` / `Null` / `Nothing` → `null`; dates → a date object (retaining the serial value); cell error values → an error value object; the 2-dimensional array of `Range.Value` → an array of rows, 0-based.
* The VS Code extension starts the runtime bundled with VS Code in Node mode (`ELECTRON_RUN_AS_NODE`), so Node.js does not need to be installed separately. The built-in debugger's `launch` strips this environment variable, so the extension starts the process and the debugger connects with `attach`.

#### 14.10.4 Semantics matched to the VBA build

* Integer arithmetic overflow (error 6), division by zero (error 11), and out-of-range array access (error 9) become run-time errors. Integer division and conversion with `as` truncate toward zero.
* Assigning from `any` (`Variant`) to a typed variable converts (an empty cell → `0` / `""`, a numeric string → a number, error 13 if it cannot be converted, and conversion to an integer uses banker's rounding).
* Arrays and structs (`struct`, anonymous object types, tuples) are value types (copied on assignment, passed by reference to functions). A `byref` argument rewrites the caller's variable.
* Floating-point numbers are converted to strings with 15 significant digits (`0.1 + 0.2` is `0.3`). `Math.round` rounds half away from zero, and `trim` removes only half-width spaces.
* `try { } catch { resume; }` ignores errors statement by statement and proceeds to the next statement. The `e` in `catch (e)` has `code` / `description` / `source` / `rasFile` / `rasLine`.
* Dates are held as the same value as VBA's `Date` (days since 1899-12-30). The `m` / `q` / `yyyy` intervals of `dateAdd` clamp to the end of the month (one month after 1/31 is 2/28; it does not carry over to 3/3 as JavaScript's `setMonth` does), while `d` / `h` and the like carry across months and years. If the result is outside the years 100 to 9999, it is error 5. `dateSerial` carries out-of-range months and days, and reads years 0 to 29 as 2000s and 30 to 99 as 1900s. For date-times before 1899-12-30, the time is held as a fraction with the same sign as the day (1899-12-29 6:00 is `-1.25`). A string for a nonexistent date (`2026/13/40`) gives a type mismatch in `cDate` / `isDate`.
* `@fast` and `fastMode` / `suspend*` / `status` change the state of the real `Application` and restore it on exit (including abnormal termination).
* `sleep(ms)` / `waitUntil(...)` wait 20 ms at a time and call `DoEvents` in between, as in the VBA build (§10.4.1). A modeless form on display (§14.10.7; for example, a progress bar's cancel button) responds to input while waiting, and the condition of `waitUntil` can read values changed by form events. `yieldNow()` calls `DoEvents` on the spot. A `declare`d `Sleep` and `Application.Wait` stop without processing anything, as in Excel. In the playground, when the page is not cross-origin isolated, the wait is done with an empty loop.

#### 14.10.5 What is not reproduced, and limitations

* **Calls initiated by Excel:** `@on` event handlers (workbook, sheet, controls on a sheet, `WithEvents` variables), `@udf`, ribbon callbacks, and the path that calls a RAS function from hand-written VBA cannot be started (calling hand-written VBA from RAS is possible via `Application.Run`). Events raised by Excel also cannot be received by RAS handlers. In debug execution without Excel (§14.10.8), the runtime raises the workbook and sheet events caused by the program's operations and calls the `@on` handlers. User forms are displayed and run in VS Code, not in Excel (§14.10.7).
* **`typeof` for numbers:** JavaScript numbers do not distinguish `Long` from `Double`. `typeof` returns the type name when the static type contains only one numeric type (such as `double` or `string | double`); otherwise it returns `"Long"` for integers and `"Double"` for everything else. So narrowing a union type that contains several numeric types, such as `int | double`, with `typeof` can give a different result from the VBA build.
* **Numeric type precision:** `long`, `currency`, and `decimal` are represented as double-precision floating-point numbers (`long` becomes inexact above 2^53, and `0.1m + 0.2m == 0.3m` does not hold for `decimal`). `float` is computed in double precision.
* **VBA standard functions:** The commonly used ones (strings, conversion, dates, math, `MsgBox`, `CreateObject`, and the typical `Format` formats) are implemented in JavaScript. An unsupported function raises an error when it is called. Unsupported `Format` formats are delegated to Excel's `TEXT` function. Locale-dependent notation (such as the default date format) may not match VBA.
* **`CreateObject` / `new` (COM objects):** On Windows with the COM addon (`ras_com.node`), real COM objects are created (even without Excel). In debug execution without COM (Mac, Linux, and Windows where `ras.debug.excel` is `standIn`), `Scripting.FileSystemObject`, `Scripting.Dictionary`, `VBScript.RegExp`, and `ADODB.Stream` are created with the runtime's JavaScript implementation (`ras-scripting.js`). Any other ProgID (`ADODB.Connection`, `WScript.Shell`, `MSXML2.XMLHTTP`, and so on) is error 429. The JavaScript implementation follows the behavior of Japanese Windows. The `charset` of `ADODB.Stream` is `utf-8`, `unicode` (UTF-16 LE), `unicodeFFFE` (UTF-16 BE), `shift_jis`, `euc-jp`, `iso-2022-jp`, and their aliases (such as `windows-31j`); anything else is a character encoding that Node's `TextDecoder` knows (for writing, only single-byte encodings). As in ADO, a BOM is added to UTF-8 and UTF-16 text written at the start of the stream, and the BOM is removed from text read from the start. Errors also use ADO's numbers (3001 invalid argument, 3002 cannot open the file, 3004 cannot write, 3219 operation not allowed, 3704 closed).
  * **Files:** `FileSystemObject` file and folder operations (copy, move, and delete accept wildcards), `File` / `Folder` / `Files` / `Folders`, and `TextStream` reading and writing. Drives (`drives` / `getDrive`) are not supported. Errors use VBA's numbers (53 file not found, 76 path not found, 58 already exists, 62 end of file, 70 cannot write).
  * **Character encoding:** Text files are read and written in ANSI (Shift_JIS, code page 932), as on Windows. Specifying `unicode` / `tristateTrue` gives UTF-16 (with a BOM). Reading a UTF-8 file as ANSI produces garbled text, as on Windows.
  * **Paths:** On Mac and Linux, `\` is treated as a path separator in addition to `/` (code written like `folder + "\\data.txt"` works as is). Methods that handle only the path string, such as `getParentFolderName`, accept either separator.
  * **Dictionary:** Key order, `compareMode`, the behavior that reading a missing key adds it with an empty value, and the error numbers (457, 32811) are the same as the real one.
  * **Regular expressions:** The pattern is interpreted as a JavaScript regular expression (VBScript regular expression syntax is a subset of it). `global` / `ignoreCase` / `multiline`, `test` / `execute` / `replace` (`$1`, `$&`). A pattern error is error 5017.
* **File operations using file numbers:** `fileOpen` / `printLine` / `lineInput` / `fileGet` and the like, and VBA standard functions such as `dir` / `kill`, read and write real files with the runtime's JavaScript implementation (§15.3.2).
* **`declare` (DLL functions):** Only `kernel32`'s `Sleep` / `GetTickCount` / `GetTickCount64` / `GetCurrentProcessId` / `QueryPerformanceCounter` / `QueryPerformanceFrequency` have substitute implementations. Anything else raises warning `W1410` and raises an error when called.
* **Speed:** Access to Excel is an inter-process COM call, so a loop that reads and writes cells one at a time is much slower than the VBA build.
* **The running Excel:** The state is not that of a running macro, so the user can operate Excel both while stopped and while running.

#### 14.10.6 Monitoring Excel dialogs

A COM call does not return while Excel is showing a modal dialog. This mainly happens in the following cases during debug execution, and since Excel is behind VS Code, the program looks frozen if nothing is done.

* A hand-written `Worksheet_Change` or similar, triggered by writing to a cell, caused a run-time error (the "Run-time error" dialog)
* Hand-written VBA has a compile error, and an event or `Application.Run` caused the VBE to show a dialog
* `MsgBox` / `InputBox` in hand-written VBA
* Excel's own confirmations (deleting a sheet, overwriting on save, updating links, whether to open read-only, and so on)

Only while a call has not returned for 0.3 seconds or more, `ras_com.node` inspects the top-level windows of the Excel process on a separate thread (when no call is pending, such as while stopped at a breakpoint, it does nothing).

* **Detection:** Among the windows of the target process (the owner of `Application.Hwnd`), those whose class is `#32770` (standard dialog), `NUIDialog`, or `bosa_sdm_*` (Office's own dialogs) and that are enabled. Visibility (`IsWindowVisible`) is not a condition: when Excel is in the background, a run-time error dialog may be created but not drawn (a `#32770` that has an owner and buttons is a target even when hidden).
* **Reading the contents:** The title, the text of `Static` controls, and the captions, control IDs, and enabled state of `Button` controls are read with Win32. For Office's own dialogs that have no child windows, the text and button names are read with UI Automation (if they cannot be read, only the title is reported).
* **The kind is not determined from caption text:** Buttons are identified by control ID (`IDOK` / `IDCANCEL` …) and access key (`&E`, or `終了(E)` in the Japanese edition). A `#32770` with 3 to 4 buttons that have the access keys C, E, and D is a VBA run-time error.
* **Notification:** A dialog that is found is written to standard error exactly once, as a single line starting with `[ras] Excel …` (title, text, buttons). The VS Code extension shows this line as a notification. If Excel keeps rejecting calls but no dialog is found (for example, while a cell is being edited), a message to that effect is written once after 3 seconds. When it fails with the 60-second timeout, the open dialogs are included in the error message.

How dialogs are handled is chosen with `dialogs` in `launch.json` (or the setting `ras.debug.dialogs`, or the environment variable `RAS_DIALOGS`).

| Value | Behavior |
|---|---|
| `notify` (default) | Notifies and brings the dialog to the front (if the OS refuses to bring it to the front, the taskbar flashes). The user responds |
| `dismiss` | Notifies, and then closes the dialog with a response if one can be chosen safely (see below). Intended for runs nobody is watching (agents, CI) |
| `off` | No monitoring |

Responses that `dismiss` chooses:

| Dialog | Response |
|---|---|
| A VBA run-time error | "End" (access key E). "Debug" is not chosen because it leaves the VBE in break mode and later COM calls would no longer go through |
| Has an `IDCANCEL` / `IDCLOSE` button | That button |
| Has only one possible response (excluding Help; an information message or a compile error) | That button. If the call still does not return after closing a VBE dialog (a compile error), VBA is stopped in break mode, so the VBE's "Reset" (control ID 228) is run to make the call return (as with "End" for a run-time error, VBA's state is reset) |
| An Office dialog with no child windows | `WM_CLOSE` (treated the same as Cancel) |
| Anything else (those that need a choice, such as "Yes / No") | Not closed. It only notifies and waits for the user's response |

Buttons are pressed with `BM_CLICK`, and if the dialog does not close, it retries with a `WM_COMMAND` notification (up to 3 times). It does not give responses that involve entering a value and continuing (such as typing into an `InputBox`). As a result of closing the dialog, the original call may return with an error (such as error 1004 for a canceled operation).
