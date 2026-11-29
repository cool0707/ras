# RAS Language Specification (Draft v0.9)

> Changes from v0.8
> * Members and globals of Excel / VBA / Office are referenced with JavaScript naming conventions (camelCase): `ws.cells(r, 1).value`, `msgBox(...)`. The generated VBA uses the spelling from the type library (§15.3.1)
> * Host collections such as `worksheets` support the same `filter` / `map` / `forEach` etc. as arrays (§4.4)
> * Added the literal `0cAA` (= 27), which writes an Excel column number as column letters (§2.2)
> * Added C#-style ranges `xs[1..^1]`, from-the-end indexes `xs[^1]`, and `for (const i of 0..n)`. Added the array methods `step(n)` and `toReversed()` (§4.5)
> * `ras check --fix` and the editor quick fix rewrite names written with VBA spelling (§7.3, §16.2)
> * Added named arguments `f(a: 123, c: "abc")` (§3.3). The editor completes argument names (§16.2.1)
> * Added `range.extend(up, down, left, right)`, which returns a range with rows and columns added on each side (§9.4.1)
> * A sheet's `range` can also be called with four row/column numbers (`ws.range(2, 4, 8, 9)` = D2:I8) (§9.4.2)
> * Added the property `range.lastCell`, which returns the bottom-right cell of a range (`ws.usedRange.lastCell`; §9.4.3)
> * Added extension methods for Range, sheets, and workbooks as bundled libraries (usable without an import; §3.2.4, §9.5): the search methods `find` / `findAll` / `findByHeaders`, `stepOffset` / `stepResize`, which traverse while taking merged cells and hidden rows and columns into account, `lastRow` / `lastColumn`, `readTable` / `writeTable`, which read and write tables selecting columns by heading, `book.sheet`, which returns a sheet by name or regular expression, `book.copySheet`, and `workbooks.opened` / `ensureOpen`
> * Added string extension methods (width `width` / `leftWidth` / `rightWidth` / `midWidth`, `toValue`, `countMatchChars`, `longestCommonSubsequence`), regular-expression separators for `split`, `trim(chars)`, array `unique()` / `flat()`, the `path` / `fs` libraries, and `console.time` / `timeLog` / `timeEnd` (§15.4)
> * Added reading and writing of text files with a specified encoding (`fs.readText` / `writeText` / `readLines` / `writeLines` / `detectEncoding`; UTF-8 (with or without BOM), Shift_JIS, EUC-JP, JIS, UTF-16), and parsing and writing of CSV, JSON, and XML (the `csv` / `json` / `xml` libraries). Bundled type definitions for `ADODB.Stream` (§15.3, §15.4.4 to §15.4.7)
> * Added `` fx`SUM(A1:A10)` ``, the counterpart of VBA's `[A1]` and `[SUM(A1:A10)]` (shorthand for `Evaluate`; §2.7). The contents are colored as an Excel formula, and worksheet functions are completed
> * Added regular expression literals `/abc/i` (which create a `VBScript.RegExp`). The flags are `g`, `i`, `m`, and `w`, which does not distinguish half-width from full-width (§2.8)
> * Added debug execution of user forms (§14.10.7) and execution in Excel (§14.11.8)
> * Specified the targets of find-references and rename and the names they reject, the kinds of semantic tokens, and the insertion position of not-yet-imported completion candidates (§16.2.5 to §16.2.7)
> * Added union types `A | B` and type narrowing with `instanceof` / `typeof` (§2.6). Among the members of the bundled type definitions that returned Object / Variant, those whose value type is determined were changed to union types (`activeSheet` and `sheets(1)` are `Excel.Worksheet | Excel.Chart`, `getOpenFilename()` is `string | boolean | any[]`, and so on) (§2.6.5)
> * Type parameters of classes and interfaces can now have a default type argument `T = type` (§2.4.1)
> * Added tests (`ras test`). Written in vitest style (`describe` / `test` / `expect`) in `*.test.ras` files under `test/`, and run without starting Excel using the Excel stand-in (§14.10.8) (§14.12)
> * The "Generate test" action of the editor (VS Code extension and playground) adds a test skeleton for a function to `test/` (§14.12.10)
> * Standard modules in `src/` can be referenced by module name without `import`, like sheet code names (`Main.hoge()`; §12.1.2)
> * `import "validation";`, which imports no names, is now a warning (`W0122`; §12.1.3)
> * `import` paths are written as paths from the project folder in every file (`import { hoge } from "src/main"`; §12.1.3). File-relative paths (`./main`, `../src/main`) are removed (warning `W0121`; rewritten by `ras check --fix`)
> * RAS files and VBA modules now correspond one to one (§12.1.1). Code for sheets and `ThisWorkbook` is written in `objects/<code name>.ras` and `objects/ThisWorkbook.ras`, and that file becomes the entire document module (§12.2). Events of ActiveX controls on a sheet (§12.2.1) and `WithEvents` events (§12.2.2) can be received with `@on`. Procedures added in the VBE are imported into the RAS file (§14.7.3). Removed: the way of writing sheet event handlers (`@on("Sheet1.Change")`) in any file, `<code name>Events.ras`, and the RAS-managed region of document modules
> * Added `on` / `addEventListener`, which attach event handlers at run time (§12.2.3). For controls, sheets, workbooks, and `Application`, a class holding a `WithEvents` variable is generated and attached. For shapes, the macro name is set in `OnAction`. Arrow functions in form and sheet files now correctly refer to `this` and to that file's functions and variables (§4.1)
> * Added form input validation (zod-style schemas and `FormValidator`, which validate when input is committed and show the error in a label below the control) as the bundled library `validation` (§14.11.12)
> * Added the progress bar `ProgressBar` to form controls (caption, ratio, bar. It is written as a combination of labels and operated through a bundled class with `value` and so on. The default bar color is the Windows accent color) (§14.11.13)
> * Added the file / folder picker `FilePicker` to form controls (a text box and a button. The button shows `Application.FileDialog`, and `browse()` returns an array of the selected paths (an empty array on cancel). Paths can also be pasted) (§14.11.14). `Application.FileDialog` in execution without Excel can now respond, like `getOpenFilename`
> * Added dialogs assembled in code without creating a form design (`choose` with arbitrary buttons, `Dialog`, which lays out input fields, and the modeless progress bar `Progress`) (§14.11.15). Controls are laid out at run time on the bundled empty form `RAS_Dialog`. `DoEvents` in debug execution now receives operations on the displayed form
> * `any` holding a VBA array can now be handled with the same subscripts as VBA (§4.6). Multiple subscripts `v[i, j]`, and `redim(a, 1, n, 1, 3)` / `redimPreserve` / `erase` (`ReDim` / `ReDim Preserve` / `Erase`)
* Added the `debugger;` statement, which pauses debug execution (§14.10.9). The VBA build outputs nothing. In the playground, you can debug by placing breakpoints in `.ras` files in the browser's developer tools (§14.10.10)
> * Added `ras sheet` and the VS Code commands, which add, duplicate, delete, and rename sheets in the workbook and in the `objects/` files together (§14.16). For a sheet duplicated in Excel, sync duplicates the source file (§14.7.2)
> * Added the anchor `anchor` to form controls (§14.11.16). When the form size changes, the generated `UserForm_Resize` code moves and stretches controls according to the specified edges. The designer selects it with a cross-shaped diagram like Visual Studio's, and it also follows form resizing. The designer toolbar gains snap to grid, snap size to grid, spacing (equalize, widen, narrow, remove), and center
> * Added `resizable` to forms (the user can change the size by dragging the border) and the minimum and maximum inner sizes `minimumWidth`, `minimumHeight`, `maximumWidth`, `maximumHeight` (§14.11.17). The generated code adds a border with the Windows API and restores the size to the range in `UserForm_Resize`. Forms in debug execution can also be resized by dragging the border, and resizing a form in the designer also stays within the range
> * Import of hand-written VBA from a workbook (§14.7.1) now works on real workbooks. Class modules are imported as `class`. After conversion, the result of type checking is used to rewrite (numeric conditions, the default member of `Range`, bitwise `And` / `Or` / `Not`, implicit type conversions), and anything that cannot be written in RAS, or a procedure that still does not compile after conversion, is imported as is as a `vba` block (§14.7.4). Added the `` vba`…` `` block, `letValue`, and `dynamicArray` for this. A template string can now be written inside `${…}` of a template string.
> * Top-level `get` / `set` in module, sheet, and form files can now declare properties of that module (VBA `Property Get` / `Let` / `Set`). Accessors, including those of classes, can take arguments (`get item(key: string): T` / `set item(key: string, value: T)`, assigned as `obj.item("k") = v`). Members of `object` / `any`, and Excel / VBA members marked `@property` in the type definitions (`listBox.selected(i)`, `ws.cells(r, c)`, and so on), can also be assigned to in call form (§3.6)
> * Added the placeholder `placeholder` to `TextBox` (§14.11.18). It is written as a label overlaid on the box and shown in gray while the box is empty and has no focus. Releasing the mouse button over the label hides it and moves focus to the box, and it is shown again when editing ends with the box empty
> * Made `implements` an error for an interface that has a member whose name contains `_` (including reserved words that get a trailing `_`) (`E0342`; VBA's `Implements` cannot implement such members. §12.1.1)

> Changes from v0.7
> * Made structs (`struct`) the basic container for data, and added object literals, anonymous object types, tuples, and destructuring (§2.5)
> * A `Map<K, V>` whose value is a struct is automatically converted to a class that holds an array of structs and a key-to-index mapping (§2.5.6)

> Changes from v0.6
> * Added editor support (IntelliSense: member lists, quick info, parameter info, etc.) and documentation comments (JSDoc style) (§16)
> * Selected the reference implementation and the libraries to adopt (§17). Replaced "Main crates (planned)" in §7.2 with §17
> * Moved open issues to §18

> Changes from v0.5
> * Added generics. A separate function or class is emitted for each type argument actually used in the project (§2.4)

> Changes from v0.4
> * Added automatic insertion of `DoEvents` into long-running loops (with throttling) (§10.4). Accompanying this, added macro re-entry prevention and interruption with the Esc key (§12.4)
> * Limited the target host to Excel (Access / Word are not supported for the time being) (§1)

> Changes from v0.3
> * Removed the `number` type and changed the numeric types to the C#-style `short` / `int` / `long` / `float` / `double` (§2.1 to 2.3)
> * Added C#-style extension methods (§3.2)

> Changes from v0.2
> * Fixed Rust as the implementation language (§7.2)
> * Fixed that Excel for Mac is out of scope (§1)
> * Offline writing, which writes directly to `.xlsm` etc. without starting Excel, is supported from the first release (§14.9)
> * Unified Range ⇔ 2D array subscripts to start at 0 (§9)

> Main additions and changes from v0.1
> * Changed the §7 toolchain to a "single binary `ras` + thin VS Code extension" configuration
> * Changed the §2 type mapping to prioritize performance (variables whose type is determined are emitted with concrete types, not `Variant`)
> * Changed the §4 lambda expressions to "inline expansion first; generate a class only when they escape"
> * Added to §5 the conversion rules for `finally` / `using` / `throw` and for multiple `try` in one procedure
> * New: §8 optimization (`inline`, automatic expansion), §9 automatic bulk conversion between Range and 2D arrays, §10 application state control, §11 `declare` (32/64-bit), §12 automatic boilerplate generation, §13 automatic avoidance of VBA pitfalls, §14 Excel sync (live / offline), §15 project structure, §16 open issues

---

## 1. Design philosophy and basic policy

* **Target:** A transpiled language that converts to standard VBA (`.bas`, `.cls`, and the Excel document modules `ThisWorkbook` / sheet modules).
* **Syntax:** A subset of TypeScript plus the minimum extensions needed to absorb VBA-specific features. The syntax is kept so that existing TS-family editor assets (TextMate grammars, etc.) are easy to reuse. The only added keywords are `byref` / `byval` / `inline` / `noinline` / `resume`; every other extension is expressed with decorators (`@xxx`) and by repurposing existing TS syntax (`declare module`, `using`, etc.).
* **Delegation of static verification:** Strict type checking and constraint verification are handled on the RAS side (compiler and LSP).
* **Zero boilerplate:** The compiler automatically inserts the "boilerplate that must be written every time" and the "code that avoids pitfalls you step on if you do not know about them" in VBA, so the user does not have to write them (§12, §13).
* **Speed is the compiler's responsibility:** In VBA, function calls, COM calls (cell access), `Variant` arithmetic, and late binding are slow. In RAS, the compiler converts code the user writes naturally into fast VBA through inline expansion, bulk transfer, and concrete typing (§8, §9).
* **Target environment:** Excel for Windows (Office 2007 or later, 32-bit / 64-bit). **Other Office hosts such as Access / Word are not supported for the time being. Excel for Mac is out of scope** (Mac-specific `#If Mac` branches, `Lib` paths, AppleScript integration, etc. are not generated).
* **Keep the output VBA readable:** Generated code must be debuggable by humans. Every statement carries a source map that traces back to the original RAS source position (§14.8).

---

## 2. Type system and variable declarations

* **Variable and constant declarations:** Use `let` (reassignable) and `const` (not reassignable).

### 2.1 Basic data types and their VBA counterparts (changed in v0.4)

The TypeScript `number` type does not exist (writing `number` produces an error saying to use `int` or `double`). The numeric types follow C# names.

| RAS type | VBA type | Size | Notes |
|---|---|---|---|
| `byte` | `Byte` | 8-bit unsigned | |
| `short` | `Integer` | 16-bit | |
| `int` | `Long` | 32-bit | Default type of integer literals |
| `long` | `LongLong` | 64-bit | 64-bit Office only. In targets that include 32-bit, use outside a `#If Win64` guard is an error (§11.3) |
| `float` | `Single` | 32-bit floating point | |
| `double` | `Double` | 64-bit floating point | Default type of decimal literals |
| `currency` | `Currency` | 64-bit fixed point | |
| `decimal` | `Variant` (`CDec`) | 96-bit | VBA has no variable declaration for the `Decimal` type, so it is stored in a `Variant` |

| RAS type | VBA type | Notes |
|---|---|---|
| `ptr` | `LongPtr` (VBA7) / `Long` (VBA6) | Pointers and handles. See §11 |
| `currency` | `Currency` | |
| `date` | `Date` | |
| `byte` | `Byte` | |
| `string` | `String` | |
| `boolean` | `Boolean` | |
| `any` | `Variant` | Unknown type, mixed types |
| `cellValue` | `Variant` | A cell value. An `any` that may be an error value (such as `#N/A`). §2.6.6 |
| `object` | `Object` | Late binding |
| `A \| B` (union type) | `Object` / `Variant` | `Object` if all members are object types, otherwise `Variant`. §2.6 |
| `Excel.Range` etc. | `Range` etc. (early binding) | From the host type library. §15.3 |
| RAS `class` | Generated class name | |
| `struct` / `{ a: A; b: B }` / `[A, B]` | `Type` (user-defined type) | Value type. §2.5 |
| `T[]` | Dynamic array `T()` | See the array rules in §13 |

### 2.2 Numeric literals

| Written as | Type | VBA output |
|---|---|---|
| `123` | `int` (`long` if it does not fit in `int`) | `123&` |
| `123L` | `long` | `123^` |
| `1.5`, `1e3`, `2d` | `double` | `1.5#` |
| `1.5f` | `float` | `1.5!` |
| `1.5m` | `decimal` | `CDec("1.5")` |
| `0xFF` | `int` | `&HFF&` |
| `0cA`, `0cAA`, `0cXFD` | `int` (column number; `A` = 1) | `1&`, `27&`, `16384&` |

* **Column number literal (`0c`):** Writing Excel column letters after `0c` gives an `int` with that column number (1-based) (`ws.cells(r, 0cAA)` becomes `ws.Cells(r, 27&)`). Case is not distinguished. A value beyond `0cXFD` (16384, the last column in Excel 2007 and later), or anything other than column letters (`0c1`, a `_` separator) is a syntax error. A type suffix cannot be added (`L` is also treated as a column letter). It can also be used in ranges (`for (const c of 0cB..0cE)` covers columns B to D).
* In VBA, an integer literal with a small value becomes the `Integer` type, and `300 * 200` overflows in `Integer` arithmetic. RAS **always emits numeric literals with a type suffix** to avoid this pitfall.
* Assignment to a `short` / `byte` variable is implicitly allowed if the constant is within the range of that type (same as C#).

### 2.3 Numeric operations and type conversion

Follows the C# rules.

* **Type of binary operations:** Both operands are promoted to the "larger" of the two in this order: `int` < `long` < `float` < `double` (an explicit cast is required when `currency` or `decimal` is mixed in). Operations between `byte` / `short` are promoted to `int` (the pitfall where VBA's `Integer * Integer` stays `Integer` and overflows is avoided by inserting `CLng`).
* **`/` between integers:** Integer division (truncation toward 0). Converted to VBA's `\` (the operands are integer types, so VBA rounding does not occur). To get real-number division, make one side `double`.
* **`%`:** For integers, VBA's `Mod` (the sign follows the dividend, matching C#); if a real number is involved, the runtime `RAS_FMod`.
* **Overflow:** Overflow in integer arithmetic is a run-time error (VBA error 6). Overflow in a constant expression is a compile error (equivalent to C# `checked`).
* **Implicit type conversion:** Only widening conversions (`byte`→`short`→`int`→`long`, `int`→`double`, `float`→`double`, etc.) are implicitly allowed. Narrowing conversions are made explicit with `x as int` (repurposing the TS `as` syntax).
* **Real-to-integer conversion truncates:** VBA's `CLng` uses banker's rounding, so `x as int` is converted to `CLng(Fix(x))` to truncate toward 0 like C#. To round, use `Math.round(x)`.

* **Principle of concrete type output:** Variables, arguments, and return values whose type is statically determined are declared with a concrete type (because `Variant` can be about twice as slow or worse). `Variant` is used only where the type is `any`.
* **Automatic resolution of `Set`:** `Set` is added automatically to assignments of object types, based on type information. When the type of the right-hand side is not statically determined in an assignment to an `any` type, the runtime helper `RAS_Assign` (which branches on `IsObject`) is used.
* **Type inference:** The type of the initializer expression is used as is (`let x = 1` is `int`, `let y = 1.5` is `double`).

### 2.4 Generics

Type parameters can be used in functions, extension methods, and classes. VBA has no generics, so **a separate function or class is emitted for each combination of type arguments actually used in the project** (monomorphization). No common `Variant`-based implementation is emitted.

```typescript
export function maxOf<T extends Comparable>(this: T[]): T {
    let m = this[0];
    for (const v of this) if (v > m) m = v;
    return m;
}

class Stack<T> {
    private items: T[] = [];
    push(x: T): void { this.items.push(x); }
    pop(): T { return this.items.pop(); }
}

const a = ints.maxOf();          // T = int
const b = names.maxOf();         // T = string
const s = new Stack<Excel.Range>();
```

**Output VBA code:**
```vba
Public Function maxOf__Long(ByRef this_() As Long) As Long
    ' ...
End Function

Public Function maxOf__String(ByRef this_() As String) As String
    ' ...
End Function
```
For a class, one class module is emitted per type argument, such as `Stack__Range.cls`.

#### 2.4.1 Rules

* **Determining type arguments:** The type arguments of a call are inferred from the argument types. If they cannot be inferred, specify them explicitly, as in `f<int>(...)`. If they are still undetermined, it is an error.
* **Combinations emitted:** All calls in the project (including calls from inside other generic functions) are followed transitively, and only the combinations reached are emitted. A generic function that is never called emits nothing. If it is `export`ed, an information message is shown.
* **Names:** `originalName__VBAType[_VBAType...]` (for example, `maxOf__Long`, `Map__String_Long`). Arrays get `Arr` (for `T = int[]`, `__LongArr`). If a name exceeds VBA's identifier length limit (255 characters), a shortened name with a hash is used.
* **Sharing the same VBA type:** Even if the type arguments differ, combinations that produce the same VBA type notation (for example, `any` and `decimal`, or `object`s with late binding) share one implementation.
* **Macro entry points and calls from outside:** A generic function cannot be a macro entry point or the target of `@on` or `Application.Run` (error). To have it called from outside, wrap it in a non-generic function with concrete types.
* **`Set` and comparison operators:** Whether `Set` is needed (§2), whether `==` becomes `Is` or `=` (§13.2), and whether conversion through `Variant` is needed are decided for each concrete type after expansion. Each implementation is optimized as code with concrete types and is also a target of inline expansion (§8).
* **Type parameter constraints:** Constraints can be written as `T extends type`. The following constraints are provided as standard.
  * `Comparable`: types that support `<`, `>`, etc. (numeric types, `string`, `date`, `currency`)
  * `Numeric`: types that support arithmetic operations
  * `ObjectType`: object types (types assigned with `Set`)
  
  A type argument that does not satisfy the constraint is an error at compile time.
* **No infinite expansion:** Recursion in which the type argument grows with each call (such as calling `f<T[]>` inside `f<T>`) is an error.
* **Default type arguments (added in v0.9):** A type parameter of a class or interface can have a default type argument written as `T = type`. A type written with the type arguments omitted becomes that type argument (`Sheets` in `interface Sheets<T = Worksheet | Chart>` is `Sheets<Worksheet | Chart>`). Type parameters after one with a default type argument also need default type arguments (`E0171`). They cannot be written on type parameters of functions (the type arguments are inferred from the arguments).
* **Code size warning:** A warning is issued when the number of implementations emitted from one generic definition exceeds the threshold (default 16). The size limits of procedures and modules after expansion are checked by the rules in §13.8.
* **Lambdas:** Lambdas that are turned into classes inside a generic function (§4.1) are also emitted as separate classes for each combination of type arguments.

### 2.5 Structs, object literals, tuples, and destructuring (added in v0.8)

Containers that group multiple values are converted to VBA's `Type` (user-defined type). In a `Type`, the position of each field is determined at compile time, and neither memory allocation nor reference counting occurs on creation, so it is lighter than a class (which creates a COM object for each `New`) or a `Scripting.Dictionary` (late binding and hash lookup). In an array, the elements are laid out in a contiguous area.

#### 2.5.1 Structs and object literals

```typescript
struct Point { x: int; y: int; name?: string; }

function make(x: int, y: int): Point {
    return { x, y };              // name is omitted (only fields marked with `?` can be omitted)
}
```

```vba
Public Type Point
    x As Long
    y As Long
    name As String
End Type

Private Function make(ByVal x As Long, ByVal y As Long) As Point
    make.x = x
    make.y = y
End Function
```

* An object literal `{ a: 1, b: x }` (including the shorthand `{ x, y }`) becomes a value of that struct when the expected type is a struct. Missing or extra fields and type mismatches are compile-time errors. Only fields declared as `name?: T` can be omitted, and an omitted field gets the default value (`0` / `""` / `false` / an empty array).
* A literal writes directly into the destination fields (no temporary variable or copy is created). `return { ... }` writes directly to the return value, and `arr.push({ ... })` writes directly into the array element. Only when the right-hand side refers to the destination (`p = { x: p.y, y: p.x }`) is it assembled in a temporary variable and then assigned.
* A struct is a **value type**. Assignment copies, and `const q = p; q.x = 1;` does not change `p` (unlike TypeScript objects). It is passed to functions by reference (`ByRef`).

#### 2.5.2 Anonymous object types

An object literal with no expected type becomes an anonymous struct determined by its field names and value types. It can also be written in a type annotation in the form `{ a: A; b: B }`. If the field names and types are the same, it is the same type regardless of the order written (they are emitted together as one `Type`).

```typescript
const o = { count: 1, label: "two" };          // the type is { count: int; label: string }
function stats(xs: double[]): { min: double; max: double } { ... }
```

It is a different type from a named `struct` even if the fields are the same (they cannot be assigned to each other).

#### 2.5.3 Tuples

`[A, B]` is an anonymous struct with fields by position. When the expected type is a tuple, an array literal becomes that value. Elements are referenced with integer literal subscripts (`t[0]`).

```typescript
function divmod(a: int, b: int): [int, int] {
    return [a / b, a % b];
}
```

```vba
Public Type RAS_Tup1
    item0 As Long
    item1 As Long
End Type

Private Function divmod(ByVal a As Long, ByVal b As Long) As RAS_Tup1
    divmod.item0 = a \ b
    divmod.item1 = a Mod b
End Function
```

Types that contain type parameters cannot be used in the fields of anonymous object types and tuples (declare a `struct`).

#### 2.5.4 Destructuring

In `const` / `let` declarations and in the variable of `for...of`, you can write an object pattern `{ a, b: alias }` and an array pattern `[a, , c]`. They expand into declarations that extract struct or tuple fields and array elements. Nested patterns, default values, and `...` are not supported.

```typescript
const { x, y: py } = make(1, 2);
const [q, r] = divmod(17, 5);
for (const { x, y } of points) total += x * y;
```

```vba
ras_d1 = make(1&, 2&)
x = ras_d1.x
py = ras_d1.y
```

#### 2.5.5 Arrays of structs

When the `T` of `T[]` is a struct, it becomes an array `Dim a() As T`. `push` in a loop uses the capacity-doubling method (§13.3), and literals write directly into elements.

In VBA, `for (const p of ps)` copies each element into `p`, but if the loop body only reads the fields of `p` and the array cannot be changed during the loop, the element is referenced directly without copying.

```typescript
for (const p of ps) total += p.x + p.y;
```

```vba
For ras_i = 0 To RAS_Len_Point(ps) - 1&
    total = total + (ps(ras_i).x + ps(ras_i).y)
Next ras_i
```

The element is not referenced directly (it is copied) when any of the following holds: `p` is used as a whole (assigned or passed to a function), the fields of `p` are modified, or the loop body touches the array itself. When the array is an argument, there is the further condition that the loop body does not call a function and does not assign to an array element.

An array of structs cannot be put in a `Variant`, so the length is obtained not with the runtime `RAS_Len` but with `RAS_Len_<type name>`, generated for each struct. For the same reason, `indexOf` / `includes` / `join` / `sort` / `reverse` cannot be used (methods that take a callback, such as `findIndex`, can be used; write the arrow function directly as the callback).

#### 2.5.6 `Map` whose value is a struct

A struct cannot be put in a `Scripting.Dictionary`. When the `V` of `Map<K, V>` is a struct, the compiler replaces this type with a class (`RAS_StructMap__<K>_<V>.cls`, one for each combination of `K` and `V`) that lays out the values in an array of structs and keeps only the key-to-index mapping in a Dictionary. Usage is the same as a normal `Map` (`get` / `set` / `has` / `delete` / `size` / `keys()` / `values()` / `clear()`).

```typescript
const m = new Map<string, Point>();
m.set("a", { x: 1, y: 2 });
total += m.get("a").x;
```

* `get` returns a copy of the value. For a key that is not registered, it returns a struct with all fields at their default values (check with `has`). To change a value, take it out into a variable, modify it, and `set` it again (`m.get(k).x = 1` is an error because it would assign to a copy).
* Reference by subscript (`m[k]`) is not supported.
* There is one object per map, and no object is created per element.

#### 2.5.7 Places where structs cannot be used

A VBA `Type` cannot be converted to a `Variant` and cannot appear in the public members of a class module. The following are compile-time errors.

* Assigning to `any` / `object`, or passing to a function that takes `any` (including `console.log`). Pass the fields individually.
* `public` fields of a class (make them `private`), and members of an interface. They can be used in the arguments and return values of class methods (emitted as `Friend`).
* The arguments, return value, and captures of an arrow function that is stored in a variable or passed as an argument (one that is converted to a class; §4.1).
* 2D arrays of structs, and `null`.

Use a `class` when you want to share references, hold `null`, or put it in `any`.

### 2.6 Union types (added in v0.9)

A type whose value is one of several types is written `A | B`. Unlike `any`, only operations common to all members can be used; anything else is used after narrowing the type with a type guard (§2.6.4).

```typescript
function describe(s: Excel.Worksheet | Excel.Chart): string {
    s.activate();                                  // common members can be used without narrowing
    if (s instanceof Excel.Worksheet) {
        return `${s.name}: ${s.usedRange.address()}`;  // here s is Excel.Worksheet
    }
    return s.chartTitle.text;                      // here s is Excel.Chart
}

function cellText(v: string | double): string {
    if (typeof v == "String") return v;            // v: string
    return v.toFixed(2);                           // v: double
}
```

**Output VBA code:**
```vba
Private Function describe(ByVal s As Object) As String
    s.Activate
    If (TypeOf s Is Worksheet) Then
        describe = s.Name & ": " & s.UsedRange.Address()
        Exit Function
    End If
    describe = s.ChartTitle.Text
End Function

Private Function cellText(ByVal v As Variant) As String
    If TypeName(v) = "String" Then
        cellText = v
        Exit Function
    End If
    cellText = RAS_ToFixed(v, 2&)
End Function
```

#### 2.6.1 Types and storage

* **VBA type:** If all members are object types (classes, interfaces, host types, `object`, `Map`, function types), it is stored in an `Object`; otherwise in a `Variant`. Member access uses late binding.
* **Normalization:** Nested union types are flattened and duplicate members are removed. Members are displayed with value types first, then object types (`int | string` is shown as `string | int`). If `any` is included, the result is `any`; if `object` is included, the other object types are absorbed into `object`.
* **`null`:** `| null` can be written only on union types that include an object type (`Excel.Range | string | null`). `string | int | null` is an error.
* **Types that cannot be included:** `void`, structs (they do not fit in a `Variant`; §2.5.7), type parameters, and `wstr` / `astr`.
* Unions can also be used in array elements, `Map` values, type arguments, and type aliases (`type Shape = Circle | Square;`, `(Circle | Square)[]`, `Box<string | int>`).

#### 2.6.2 Assignment and operations

* **Assignment:** A value that can be assigned to any of the members can be assigned to the union type. A value of a union type can be assigned to a type to which all members can be assigned (`Excel.Worksheet | Excel.Chart` can be assigned to `object`).
* **Assignment to a type that only some members can be assigned to:** The assignment is made with a warning (`W0306`) (`const ws: Excel.Worksheet = activeSheet;`). As with VBA's `Set ws = ActiveSheet`, if the value turns out to be a member that cannot be assigned (a chart sheet), a run-time error occurs (for value types, VBA's implicit type conversion applies). The warning is not issued if you narrow with `instanceof` / `typeof` or convert with `as`. Assignment to a type that none of the members can be assigned to is an error.
* **Numeric widening:** A value that is accepted by widening rather than being exactly a member's type is converted to that member's type before being stored (putting `1` into `string | double` gives `CDbl(1&)`). This is because `typeof` returns the type name of the stored value.
* **`==` / `!=`:** Can be written if the value can be compared with any of the members. When comparing union types stored in a `Variant`, values of different kinds (number, string, boolean, date, error value, object) are not equal (unlike VBA's `=`, it neither converts nor raises an error; the runtime `RAS_UnionEq`). Two error values (such as `#N/A`) are compared by error number.
* **Ordering comparisons and string concatenation:** Can be written only when they work for all members (`<` between `int | double` values, `"a" + v`). Perform arithmetic after narrowing.
* **`as`:** Can be written if conversion to or from any of the members is possible (`v as double`).
* **Conditional operator and array literals:** A union type is not inferred from values of different types (`cond ? 1 : "a"` is error `E0302`). Add a type annotation, as in `const x: string | int = ...`.

#### 2.6.3 Members

* **Common members:** A property or method can be used when all member types have a member with the same name. Completion also shows only the common members. Members of a union type that includes a value type cannot be referenced (extension methods that accept a union type as the receiver can be called).
* **Properties:** The type is the union of the types of each member. Properties whose type differs between members, and properties that are read-only in any member, cannot be assigned to.
* **Methods:** The arguments must be accepted by the methods of all members. The return value is the union of each member's return value (`void` if any of them is `void`). Named arguments can be used only when the argument names and order are the same in every method. Generic methods cannot be called.
* **Members that exist in only some types:** When a member of a host type (Excel, etc.) exists in only some of the member types, a warning (`W0305`) is issued, and it is typed as a member of the type that has it and called with late binding (`activeSheet.cells(1, 1)` is `Excel.Range`; a run-time error occurs if a chart sheet is active). A member that exists only in a RAS class is an error.
* **Members not in the type definitions:** A host member that is in none of the member types' type definitions is called with late binding after warning `W0301`, the same as for a single type.

#### 2.6.4 Type narrowing

For local variables and arguments, the type is narrowed by type guards in conditional expressions.

| Type guard | When the condition is true | When the condition is false |
|---|---|---|
| `x instanceof T` | `T` (for a union type, the members that can be instances of `T`) | The union type with the members of `T` removed |
| `typeof x == "name"` | The members whose `TypeName` is "name" (`"String"` → `string`, `"Long"` → `int` and enums, `"Worksheet"` → `Excel.Worksheet`) | The other members |

* **Combinations:** `!=` and `!` swap true and false. The result of `a` applies to the `b` in `a && b` and in `a || b`. If `x instanceof A || x instanceof B` is true, the type is `A | B`.
* **Scope of effect:** Each branch of `if`, each branch of the conditional operator, the body of `while` / `for`, and the right-hand side of `&&` / `||`. When one branch of an `if` exits with `return` / `throw` / `break` / `continue`, it also applies to the statements after the `if` in the same block.
  ```typescript
  if (!(s instanceof Excel.Worksheet)) return;
  s.cells(1, 1).value = 1;   // s: Excel.Worksheet
  ```
* **`any` / `object`:** Narrowed by `instanceof` (`activeSheet`, etc.). `any` is also narrowed by basic type names such as `typeof x == "String"`.
* **Not narrowed:** Variables that are assigned within that scope (`=`, compound assignment, `++` / `--`), module variables, fields, and `this`. A narrowed variable cannot be passed to a `byref` argument (`E0415`; because if the callee rewrites it, the narrowing no longer holds).
* **`typeof` names:** `typeof` returns the same names as VBA's `TypeName` (`"String"`, `"Long"`, `"Double"`, `"Boolean"`, class names). Comparing with JavaScript names (`"string"`, `"number"`, etc.) never matches, so a warning (`W0312`) is issued.
* **Generated VBA:** The variable stays in its declared type (`Object` / `Variant`), and members at narrowed locations are also called with late binding. `instanceof` becomes `TypeOf … Is`, and `typeof` becomes `TypeName`.

#### 2.6.5 Union types in the bundled type definitions

Among the members for which the type library returns Object / Variant, those whose actual return type is determined are made union types in the bundled type definitions.

| Member | Type |
|---|---|
| `activeSheet`, `application.activeSheet`, `Workbook.activeSheet`, `Window.activeSheet` | `Excel.Worksheet \| Excel.Chart` |
| Elements of a sheet collection (`sheets(1)`, `for (const s of thisWorkbook.sheets)`, `Window.selectedSheets`, `sheets.add()`) | `Excel.Worksheet \| Excel.Chart` |
| `Worksheet.next`, `Worksheet.previous` | `Excel.Worksheet \| Excel.Chart` |
| `Shape.parent`, `Shapes.parent`, `ChartObject.parent`, `ChartObjects.parent`, `PageSetup.parent` | `Excel.Worksheet \| Excel.Chart` |
| `Chart.parent` (the workbook for a chart sheet, a `ChartObject` for an embedded chart) | `Excel.Workbook \| Excel.ChartObject` |
| `Name.parent` (the workbook for a workbook-level name, the sheet for a sheet-level name) | `Excel.Workbook \| Excel.Worksheet` |
| `Window.rangeFromPoint(x, y)` | `Excel.Range \| Excel.Shape` |
| `application.statusBar` (`false` when Excel manages the display) | `string \| boolean` |
| `application.getSaveAsFilename(...)` (`false` on cancel) | `string \| boolean` |
| `application.getOpenFilename(...)` (`false` on cancel; an array of paths if `multiSelect` is `true`) | `string \| boolean \| any[]` |

* **Kinds of sheets:** The sheet collection is declared as `interface Sheets<T = Worksheet | Chart>` (§2.4.1). Excel 4.0 macro sheets appear as `Worksheet` objects. Dialog sheets (`DialogSheet`) are not in the type definitions, so in a workbook that contains dialog sheets, the false branch of `instanceof Excel.Worksheet` is not necessarily an `Excel.Chart`.
* **The `getOpenFilename` array:** The array Excel returns is 1-based, but all RAS arrays are 0-based (§13.3), so the generated VBA converts it to 0-based with the runtime `RAS_Rebase1`. `typeof` gives `"Variant()"`.
* **Existing code:** `const ws: Excel.Worksheet = activeSheet;` and `activeSheet.cells(1, 1)` still compile as is, with a warning (`W0306` / `W0305`).
* **Not made union types:** Values that vary with the arguments or situation (`selection`, `application.inputBox` / `evaluate` / `run` / `caller`, `Range.value`, etc.), values that may return `Null`, and values that switch between a single object and a collection depending on whether an argument is given (`chartObjects(...)`, etc.) remain `object` / `any`. Those that may return a cell error value (`Range.value`, etc.) are `cellValue` (§2.6.6).

```typescript
const f = application.getOpenFilename("Excel workbooks,*.xlsx", 1, "Workbook to open", "Open", true);
if (typeof f == "Boolean") return;          // cancelled
if (typeof f == "Variant()") {
    for (const path of f) workbooks.open(path);
} else {
    workbooks.open(f);                     // f: string
}

for (const sh of thisWorkbook.sheets) {
    if (sh instanceof Excel.Worksheet) {
        sh.cells(1, 1).value = sh.name;
    } else {
        sh.chartTitle.text = sh.name;      // sh: Excel.Chart
    }
}
```

#### 2.6.6 Cell values (`cellValue`)

A cell value can be, besides numbers, strings, and so on, a cell error value (`#N/A`, `#DIV/0!`, etc.; `vbError` of a VBA `Variant`). When VBA compares, operates on, or converts an error value, run-time error 13 (type mismatch) occurs only if the value is an error value, which makes it hard to find in testing. Such values are represented by the type `cellValue`, and places that use them without checking are warned about.

* **Type:** `cellValue` is "an `any` that may be an error value". It is stored in a `Variant` like `any`, and `typeof` is the same. Any value can be assigned to it (`ws.range("A1").value = 1`).
* **Values of `cellValue`:** In the bundled type definitions: `Range.value` / `value2`, `evaluate` (`` fx`…` ``, and `evaluate` of `Application` / `Worksheet`), `match` / `index` / `vLookup` of `Application`, and `cvErr`. `toArray()` / `usedTable()` are `cellValue[][]`, and `toColumn()` / `toRow()` are `cellValue[]`. A subscript of `cellValue` and an element in `for...of` are also `cellValue` (the `value` of multiple cells is a 2D array). A variable or function return value without a type annotation is inferred as `cellValue`, like any other type. You can also write `cellValue` on your own functions, fields, and arguments.
* **Warning (`W0313`):** A warning is issued when a `cellValue` value is used as follows: comparison (`==` / `!=` / `<`, etc.), operation (`+` / `-` / `!` / `++`, etc.), condition (`if` / `while` / `&&` / ternary operator), `switch`, subscript, conversion with `as` (except `as any`), and assignment to a variable, argument, return value, or field of a type other than `cellValue` (including `any`, since once it is put in `any` it is no longer warned about afterward). No warnings are issued in test files.
* **Uses that are not warned:** `== null` / `!= null` (they become `IsEmpty` / `IsNull`), `??` (an error value is not `null`, so the result is also `cellValue`), `typeof`, template literals (they become `Error 2042`, same as `CStr`), member references, assignment to `cellValue` variables, arguments, and fields, and `as any` (which states explicitly that it is used as is). In the bundled type definitions, arguments that accept error values are `cellValue` (`isError`, `isNumeric`, `isDate`, `isEmpty`, `isNull`, `isObject`, `isArray`, `typeName`, `varType`, `debug.print`, the lookup value of `match` / `vLookup` of `Application`, and the judgment functions of `WorksheetFunction` such as `isError` / `isNA` / `isErr` / `ifError` / `ifNa`). `console.log` also accepts it.
* **Narrowing (same scope as §2.6.4):** For a `cellValue` in a local variable or argument, it becomes `any` on the false side of `isError(v)` (VBA's `IsError`, `WorksheetFunction.IsError`), on the true side of `isNumeric(v)` / `isDate(v)` / `isEmpty(v)` / `isNull(v)` / `isObject(v)` / `isArray(v)`, and on the false side of `typeof v == "Error"`. For other type names such as `typeof v == "String"`, it becomes that type on the true side. The same applies after exiting, as in `if (isError(v)) continue;`. If the variable is assigned within that scope, the narrowing does not hold.
* **Conversion:** `Excel.errorToNull(v)` turns an error value into `null` and changes the `cellValue` in the type to `any` (`cellValue[][]` becomes `any[][]`; §13.3). Add a default value with `??` (`Excel.errorToNull(v) ?? 0`).

```typescript
const v = ws.range("A1").value;          // v: cellValue
if (v == "Done") { ... }                  // warning W0313 (a run-time error for #N/A)
if (isError(v)) return;
if (v == "Done") { ... }                  // v: any. No warning

const rows = Excel.errorToNull(ws.range("A1:C9").toArray());   // any[][]
const price = Excel.errorToNull(ws.cells(r, 3).value) ?? 0;

function lookup(code: string) {          // the return value is inferred as cellValue
    return application.vLookup(code, Sheet2.range("A:C"), 3, false);
}
```

### 2.7 Excel formulas (`` fx`…` ``) (added in v0.9)

The counterpart of VBA's `[A1]` and `[SUM(A1:A10)]` (shorthand for `Evaluate`) is a template literal with the tag `fx`. `[…]` is not used because it cannot be distinguished from an array literal.

```typescript
const total = fx`SUM(A1:A10)`;                      // Evaluate("SUM(A1:A10)")
const price = ws.fx`VLOOKUP(${code}, 'Price list'!A:C, 3, FALSE)`;
                                                    // ws.Evaluate("VLOOKUP(" & code & ", 'Price list'!A:C, 3, FALSE)")
ws.range("B1").value = fx`TODAY()`;
```

* **Meaning:** `` fx`formula` `` is the same as `evaluate("formula")`, and `` obj.fx`formula` `` is the same as `obj.evaluate("formula")`. The type of the value is `any`. An unqualified `fx` becomes VBA's `Evaluate(…)`, like an unqualified `evaluate` (as with VBA's `[…]`, it is `Application.Evaluate` in a standard module and that sheet's `Evaluate` in a sheet module).
* **`${…}`:** As in an ordinary template literal, the value of a RAS expression is converted to a string and embedded (it becomes a `&` concatenation). If there is no `${…}`, it is emitted as a string literal. A `"` inside the formula is rewritten as `""` in the VBA string.
* **Tags:** The only tag allowed is `fx`; any other tagged template is an error. No newline can be placed between `fx` and the template (a newline makes it a separate expression).
* **Conversion from VBA (§14.7.1):** `[A1]`, `[$B$2]`, `[Sheet1!A1:B2]`, and `[SUM(A1:A3)]` in expressions become `` fx`…` ``. A bracketed name consisting only of an identifier (`[name]`, such as `[_Default]`) stays as a name.
* **Editor (§16.2):** The contents of the formula are colored as an Excel formula (functions, cell references, sheet names, strings, numbers, error values, `TRUE` / `FALSE`, operators; inside `${…}` it is RAS). Completion shows Excel worksheet functions (about 520 in the calculation engine of the Excel stand-in; it inserts `NAME(`), and shows parameter info inside the `(` of a function and the signature and description on hovering over a function name. Nothing is shown inside formula strings or cell references. The list of functions (`crates/ras-compiler/stdlib/formula_functions.json`) is generated from the stand-in's engine, and an automated test checks that they match.

### 2.8 Regular expression literals (`/…/`) (added in v0.9)

Writing `/pattern/flags` creates a `VBScript.RegExp` (§15.3) with that pattern and those flags set.

```typescript
const re = /(\d{4})\/(\d{1,2})/g;          // Set re = RAS_SharedRegExp("(\d{4})\/(\d{1,2})", "g")
if (/^abc/i.test(s)) return;               // If RAS_SharedRegExp("^abc", "i").Test(s) Then
for (const m of /[A-Z]+/g.execute(s)) n += m.length;
const guide = /^ｶﾞｲﾄﾞ\d+$/w;               // RAS_SharedRegExp("^(?:ガ|ｶﾞ)[ｲイ](?:ド|ﾄﾞ)[0-9０-９]+$")
const own = /abc/;                         // Set own = RAS_RegExp("abc")
own.ignoreCase = true;
```

* **Meaning:** The same as creating one with `new VBScript.RegExp()` and setting `pattern` and the flag properties. The type is `VBScript.RegExp`. For VBA, a call to the runtime `RAS_RegExp(pattern, flags)` is emitted (it is created with `CreateObject("VBScript.RegExp")`; no reference setting is required).
* **Reusing the object:** A literal used only for matching creates one object and reuses it (`RAS_SharedRegExp`; one per pattern and flags, created on first use). Even if written inside a loop or a function called many times, `CreateObject` and pattern parsing happen only once. This applies to literals on which `test` / `execute` / `replace` is called directly (`/^abc/i.test(s)`), and to a `const` inside a function whose variable is used only in `test` / `execute` / `replace` calls. In every other case (rewriting properties, passing as an argument, putting in a `let` or a field, returning from a function, etc.), the program could modify or retain the object, so a new object is created each time it is evaluated (`RAS_RegExp`).
* **Flags:** `g` (`global`: find all matches), `i` (`ignoreCase`: do not distinguish upper and lower case), `m` (`multiline`: make `^` and `$` also match the start and end of each line), `w` (do not distinguish half-width from full-width). They can be combined (`/abc/giw`). Other characters and duplicate flags are errors.
* **Pattern:** The characters written between `/` and `/` are passed to `pattern` as is. Unlike string literals, `\` is not doubled (`\d`). A `/` in the pattern is written `\/` (it can be written as is inside `[…]`). The syntax is that of `VBScript.RegExp` (lookbehind `(?<=…)`, named groups, etc. cannot be used). A literal is written on one line.
* **How `/` is read:** A `/` at a position where an expression starts (at the start of a statement, after an operator, `(`, `[`, `,`, `=`, `:`, `return`, etc., or after `for (const m of`) starts a regular expression literal. A `/` after a value (after a name, a literal, `)`, `]`, or `}`) is division. If there is no closing `/` on the same line, it is also read as division. To start a statement with a regular expression literal right after a `}`, enclose it in parentheses.
* **Not distinguishing half-width from full-width (`w`):** `VBScript.RegExp` has no such feature, so the pattern is rewritten at compile time so that each character also matches the character of the other width. It does not remain on the object as a flag (it has no effect on a pattern assigned later to `pattern`).
  * **Characters covered:** Alphanumerics and symbols (`!` to `~` and `！` to `～`), whitespace (half-width space and full-width space), `¥` and `￥`, and katakana and punctuation (`ｱ` and `ア`, `｡｢｣､･ｰ` and `。「」、・ー`). For katakana with a voiced or semi-voiced sound mark, two half-width characters and one full-width character match (`ｶﾞ` and `ガ`). Hiragana and kanji are left as they are.
  * **Characters:** `a` becomes `[aａ]`, and `ガ` and `ｶﾞ` become `(?:ガ|ｶﾞ)`. For katakana that can take a voiced or semi-voiced mark, it is also checked that the half-width character is not followed by a mark (`カ` becomes `(?:カ|ｶ(?!ﾞ))`; `ｶﾞ` is `ガ`, not `カ`). The same applies to symbols with `\` such as `\.` and to symbols written full-width (`．`) (`[.．]`).
  * **`\d`, `\w`, `\s`:** They also match full-width digits (`[0-9０-９]`), full-width alphanumerics and `＿`, and full-width whitespace. `\D`, `\W`, and `\S` are their negations.
  * **Character classes `[…]`:** The other width is added to each character and range (`[a-z]` becomes `[a-zａ-ｚ]`, `[^0-9]` becomes `[^0-9０-９]`, and `[ア-ン]` gets the half-width katakana added one character at a time). A character class containing katakana involving voiced or semi-voiced marks is rewritten as an alternation so that `ｶﾞ` is treated as one character (`[ガ]` becomes `(?:ｶﾞ|[ガ])`, `[カ]` becomes `(?:ｶ(?!ﾞ)|[カ])`, and `[^ガ]` means "one character other than `ガ` and `ｶﾞ` (a two-character pair like `ｶﾞ` counts as one character)"). `VBScript.RegExp` has no lookbehind, so when a negated character class `[^…]` is rewritten in this form, it does not match only a half-width voiced or semi-voiced mark (`ﾞ`, `ﾟ`) (so that it does not match only the mark of `ｶﾞ`; as a result, it also does not match a standalone `ﾞ` that does not follow katakana). Also, a `ﾞ` or `ﾟ` written in the pattern itself (`/ﾞ/w`) also matches the mark of `ｶﾞ`. `\D`, `\W`, and `\S` inside a character class are not rewritten.
  * **Left as is:** Characters written by code such as `\x41` and `A`, backreferences (`\1`), `\b`, quantifiers (`{2,3}`), and `(?:`, `(?=`, `(?!`.
  * **Combination with `i`:** Case distinction is removed with `i`. When written together with `w`, alphabetic characters also gain the full-width upper- and lowercase characters of the other width (the `a` of `/abc/iw` becomes `[aａＡ]` and also matches `ＡＢＣ`).
* **Debug execution:** Creates the same object as `new VBScript.RegExp()` (§14.10.5).
* **Editor (§16.2):** The pattern is colored as a regular expression.

---

