## 3. Function definitions and arguments (ByVal / ByRef)

To prevent the accidents caused by VBA defaulting to `ByRef`, RAS makes **`ByVal` the default** and requires pass-by-reference to be explicit.

* **Syntax:** you can write a `byref` (or `byval`) modifier before an argument name. When omitted, the argument is `ByVal`.
* **What you can pass to `byref`:** a variable (including a field or an array element). Literals and expressions cannot be passed (`E0406`). As an exception, a `byref` argument of type `any` (VBA's `ByRef … As Variant`) also accepts an expression (as in VBA, a temporary value is passed and any write to it is discarded). This is the form VBA code uses to pass a large array to a function without copying it, and import (§14.7.1) leaves `Variant` and array arguments that have no `ByVal` as `byref`.
* **Visibility:** `export function` → `Public`; without `export` → `Private`.
* **Return value:** `return expr;` is converted to `functionName = expr` plus `Exit Function` (the `Exit` is omitted for a trailing `return`). An object-typed return value becomes `Set functionName = expr`.
* **`void` functions:** emitted as a `Sub`.
* **Variadic arguments:** writing the last argument as `...rest: any[]` receives the extra arguments as an array (VBA's `ParamArray`; §3.5).

### 3.1 Conversion example

**RAS code:**
```typescript
function calculate(x: double, byref outResult: double): boolean {
    outResult = x * 2;
    return true;
}
```

**Output VBA code:**
```vba
Private Function calculate(ByVal x As Double, ByRef outResult As Double) As Boolean
    outResult = x * 2&
    calculate = True
End Function
```

### 3.2 Extension methods

Like C# extension methods, they let you add methods to existing types (primitive types, arrays, COM types such as Excel's, and RAS classes) after the fact and call them as `x.method()`.

#### 3.2.1 Syntax

The TypeScript `this` parameter syntax is reused. A function whose first argument is written as `this: Type` becomes an extension method (editor assets derived from TS highlight it as is).

```typescript
// strutil.ras
export function isBlank(this: string): boolean {
    return this.trim().length == 0;
}

export function padLeft(this: string, width: int, ch: string = " "): string {
    return this.length >= width ? this : ch.repeat(width - this.length) + this;
}

// excelutil.ras
export function lastRow(this: Excel.Worksheet, col: int = 1): int {
    return this.cells(this.rows.count, col).end(xlUp).row;
}

export function sum(this: double[]): double {
    let t = 0.0;
    for (const v of this) t += v;
    return t;
}
```

* Within the body, `this` refers to the received object (the receiver).
* Writing `byref this: T` passes the receiver by reference (for example `function inc(byref this: int) { this++; }` → `counter.inc()`). In this case the receiver must be an lvalue, and passing a literal or an expression is an error (same as §6 rule 5).
* Generics: type parameters can be used, as in `function first<T>(this: T[]): T` (§2.4).

#### 3.2.2 Call site

```typescript
import { isBlank, padLeft } from "src/strutil";
import * as xl from "src/excelutil";   // even with a namespace import, all extension methods in the module are enabled

if (!name.isBlank()) {
    code = id.padLeft(6, "0");
}
const last = Sheet1.lastRow();
```

**Output VBA code:**
```vba
    If Not StrUtil.isBlank(name) Then
        code = StrUtil.padLeft(id, 6&, "0")
    End If
    last = ExcelUtil.lastRow(Sheet1, 1&)
```

* An extension method call is converted to an ordinary function call qualified with the defining module (the receiver becomes the first argument). The run-time cost is the same as an ordinary function call, and extension methods are also subject to the inline expansion and automatic in-loop expansion of §8 (`inline function f(this: T)` is also allowed).
* The receiver expression is evaluated once, before the other arguments.

#### 3.2.3 Resolution rules

1. **Type members take precedence:** if the receiver's type (COM type library or RAS class) has a method/property of the same name, that one is called (same as C#). The extension method gets a "hidden by a type member and never called" warning.
2. **Scope:** candidates are the extension methods defined in the same module and the `export`ed extension methods of `import`ed modules.
3. **Applicability:** the receiver's static type must match the type of `this`, or be compatible through an implicit conversion (a widening conversion of §2.3, a matching array element type, class inheritance or interface implementation).
4. **Choose the most specific candidate:** when several candidates apply, the one that needs fewer conversions is chosen. If none stands out, it is an ambiguity error.
5. **Receivers of type `any` / `object`:** since the static type is unknown, extension methods are not resolved (the call becomes a late-bound member call). If an extension method of the same name is in scope, an "extension method is not used" warning is issued.
6. **`null` receiver:** even when an object-typed receiver is `Nothing`, the call is made (same as C#). Inside the extension method you can test `this == null`.

#### 3.2.4 Standard library

* Array methods such as `map` / `filter` / `forEach` / `reduce`, string methods (`trim`, `padLeft`, `startsWith`, etc.), and the Range `toArray` / `fromArray` (§9.4) are defined as extension methods of the standard library. They are resolved by the same mechanism as user-defined extension methods, and the loop fusion of §4 is performed as a compiler built-in optimization for them.
* The standard library's extension methods are imported implicitly. If a user-defined extension method with the same name and signature is in scope, the user-defined one takes precedence (with a warning).
* **Bundled libraries (written in RAS):** the extension methods for Range, sheets and workbooks (§9.5) and for strings and arrays (§15.4.1, §15.4.2) are written in RAS modules bundled with the compiler (`ras_range` / `ras_sheet` / `ras_book` / `ras_text` / `ras_array`, in files such as `crates/ras-compiler/stdlib/ras_range.ras`). An `export`ed extension method can be used in any module without an import.
  * **Priority:** type members (such as Excel's `Range.Find`) take highest priority, then the module's own and imported extension methods, and finally the extension methods of the bundled libraries. If the project has an extension method of the same name (such as `lastRow(this: Excel.Worksheet)`), that one is called without a warning.
  * **Output:** only the functions that are used (and the functions they call) are emitted, into one module per library (`RAS_Range`, `RAS_Sheet`, `RAS_Book`, `RAS_Text`, `RAS_Array`; `Option Private Module`). The VBA procedure name is `RAS_` followed by the name with its first letter capitalized (`ws.findAll(…)` → `RAS_Sheet.RAS_FindAll(ws, …)`). This is so that no procedure is created with the same spelling as an Excel member (`Find`), which would make the VBE rewrite the case of `.Find` throughout the project. `path` / `fs` / `csv` / `json` / `xml` (§15.4.3 to §15.4.7) are bundled libraries that you use via `import`, and they are emitted into `RAS_Path`, `RAS_Fs`, `RAS_Csv`, `RAS_Json` and `RAS_Xml`. To distinguish functions of the same name in two libraries, the procedure names of `csv` / `json` / `xml` include the library name (`csv.parse` → `RAS_Csv.RAS_CsvParse`, `json.parse` → `RAS_Json.RAS_JsonParse`). The `XmlNode` of `xml` becomes the class module `XmlNode`.
  * **Debug run (§14.10):** the same RAS code is converted to JavaScript and run. In a debug run without Excel, it works on the members of the Excel stand-in (§14.10.8).

### 3.3 Named arguments (added in v0.9)

An argument can be passed in the form `argumentName: value`. Use it to skip over optional arguments (those with a default value or with `?`) and specify only a later argument.

* **Syntax:** write `name: expr` inside the argument list. It can be mixed with unnamed (positional) arguments, but a positional argument cannot follow a named one (`f(1, c: "z")` is allowed; `f(a: 1, 2)` is not). Named arguments may appear in any order among themselves.
* **Calls where it can be used:** declared functions, methods, constructors (`new`), extension methods, Excel / VBA members and global functions (the argument names in `.d.ras`), and default members. Write the argument name exactly as declared (case-sensitive; Excel / VBA argument names are also camelCase: `lookAt`, `matchCase`).
* **Late binding:** it can also be written in a member call on a value of type `any` / `object` (`sheet.select(replace: false)`). Since there is no declaration, no reordering is done; it is emitted as a VBA named argument (`sheet.select replace:=False`), and VBA looks up the argument by name at run time (a wrong name causes run-time error 448). Do not write a positional argument after a named one. In the compatibility layer of `ras run` / `ras test`, the arguments are passed as positional arguments in the order written.
* **Calls where it cannot be used:** values of function type (lambdas), built-in methods such as those of arrays and strings, and `new Error` / `new Map` / `new Array`.
* **Extension methods:** the `this` argument is passed as the receiver, so it cannot be specified by name.
* **Conversion:** at compile time the arguments are reordered into declaration order, and arguments that were not specified are treated as `undefined` (the same as omitting an argument in §3.4). For a RAS function the default value is filled in; for an Excel / VBA member the argument is left blank (VBA's `,,`).
* **Evaluation order:** argument expressions are evaluated in declaration order, not in the order written. Be careful when passing several expressions with side effects.
* **Errors:** a nonexistent argument name (E0412; if only the case differs, the correct name is shown), specifying the same argument twice or a positional argument after a named one (E0413), a missing required argument (E0414), and a call that cannot use named arguments (E0411). A `...` variadic argument cannot be specified by name (E0412).

**RAS code:**
```typescript
function label(a: int, b: int = 2, c: string = "x"): string { ... }

export function demo(ws: Excel.Worksheet) {
    const s = label(a: 123, c: "abc");
    const r = ws.range("A:A").find("x", lookAt: xlWhole, matchCase: true);
    msgBox("Done", title: "Summary");
}
```

**Output VBA code:**
```vba
s = label(123&, 2&, "abc")
Set r = ws.Range("A:A").Find("x",,, xlWhole,,, True)
MsgBox "Done",, "Summary"
```

### 3.4 Omitting arguments (`undefined`)

Writing `undefined` in the middle of a positional argument list means that optional argument is not specified (`label(1, undefined, "z")`). It is treated the same as an argument skipped with a named argument.

**Passing an omitted argument through as is:** if you write an optional argument of type `any` (`tip?: any`, with no default value) as is in an argument of an Excel / VBA member or of a late-bound call, then when it was omitted (the value is `Empty`) it is also omitted at the destination (`sheet.hyperlinks.add(cell, "", screenTip: tip)`). This lets you relay an optional argument to a member that cannot accept `Empty` as a value. The output is `RAS_Opt(tip)`. When passed to a RAS function, it is passed as an ordinary value (`Empty`).

### 3.5 Variadic arguments (`...rest: any[]`) (added in v0.9)

Declaring the last argument as `...name: any[]` receives all arguments passed from that position onward as an array, in any number (VBA's `ParamArray`).

* **Declaration:** it can be written only as the **last argument** of a function (including extension methods), a class method, or a constructor (including a form's `constructor`). The type is `any[]`. `byref`, `?` and default values cannot be attached. It cannot be written in arrow functions, interface members, properties (`get` / `set`) or `declare` functions (all `E0152`).
* **Inside the function:** it is used as an ordinary 0-based `any[]` (`rest.length`, `for...of`, indexing, `push`, passing it to other functions). If no extra arguments were passed, it is an empty array (`length == 0`). It is a copy of the caller's variables, so modifying the elements does not affect the caller.
* **Call:** any number of extra arguments can be passed, each passed as `any` (`null` becomes `Empty`). If you pass an array, the array becomes a single element (it is not expanded; there is no call-site spread `f(...xs)`). It cannot be specified with named arguments (§3.3) (`E0412`). If required arguments are missing, it is `E0402` ("at least 1 required").
* **Output:** the last argument becomes `ParamArray name() As Variant`. VBA cannot pass a `ParamArray` by reference to other procedures ("Invalid use of ParamArray"), and RAS's array operations pass arrays to the runtime by reference, so at the start of the procedure it is copied to an ordinary variable (`ras_name`; an `any[]` is a `Variant`), and the body uses that. In VBA, `ParamArray` and `Optional` cannot be combined, so the arguments of a function with variadic arguments are never made `Optional` (calls from RAS fill in the default values; §3.3). For a constructor, the factory function (`New_Foo`) receives the arguments with `ParamArray` and passes the copied array to `RAS_Init`.
* **Inline expansion:** functions with variadic arguments are not expanded (§8).
* **Debug run (§14.10):** it becomes a JavaScript rest parameter (`...rest`).

**RAS code:**
```typescript
export function joinPath(first: string, ...rest: any[]): string {
    if (rest.length == 0) return first;
    return first + "\\" + rest.join("\\");
}

export function demo(): string {
    return joinPath("C:", "work", 2026);
}
```

**Output VBA code:**
```vba
Public Function joinPath(ByVal first As String, ParamArray rest() As Variant) As String
    Dim ras_rest As Variant

    ras_rest = rest
    If RAS_Len(ras_rest) = 0& Then
        joinPath = first
        Exit Function
    End If
    joinPath = first & "\" & RAS_Join(ras_rest, "\")
End Function

Public Function demo() As String
    demo = joinPath("C:", "work", 2026&)
End Function
```

### 3.6 Accessors (properties: `get` / `set`) (added in v0.9)

`get name(): T { ... }` (getter) and `set name(value: T) { ... }` (setter) declare a property. They become the VBA `Property Get` / `Property Let` / `Property Set` procedures. They exist so that `Property` procedures found in hand-written VBA can be written in RAS without changing the public name or shape. They can be written in two places.

* **Inside a class:** a property of an instance of that class (or of the class itself, if `static` is added). `private` / `protected` can also be added.
* **At the top level of a file:** a property of that module (§3.6.1). With `export` it is `Public`; without it, `Private`.

The rules are common to both.

* **getter:** returns a value. If the return type annotation is omitted, it is inferred from the body, as for functions.
* **setter:** receives the assigned value in the **last argument** (which cannot be made optional). A return type cannot be written. If the value's type is an object type (a class, `object`, an Excel object, etc.), `Property Set` is emitted; otherwise `Property Let` is emitted, and the assigning side uses or omits `Set` accordingly. If the value's type is `any` (`cellValue`, or a union of a value and an object), it can become either `Let` or `Set` depending on the assigned value (§2.3), so both a `Property Let` and a `Property Set` with the same body are emitted.
* **Read-only and write-only:** a property with only a getter cannot be assigned to (`E0323`). A property with only a setter cannot be read (`E0326`; `+=` and `++` also read, so they cannot be used).
* **Getter and setter must agree:** the getter's type and the setter's value type must be the same. For a property with arguments (§3.6.2), the setter's arguments are the getter's arguments plus one value argument (the number, types and optionality must match; the argument names may differ). VBA cannot compile a mismatched `Property Get` / `Let`, so RAS reports an error (`E0155`).
* **Things that cannot be written:** type parameters, `byref` arguments, the `this` argument of an extension method, and `@macro`, `@on`, `@init`, `@udf`, `@ribbon` (`E0155`). Accessors are not inline-expanded (§8). They cannot be written in type definitions (`.d.ras`); there a property is written as `name: T`, and a property with arguments as `name(index: K): T` (§15.3).
* **Doc comments:** they can be written on both the getter and the setter, but a VBA property has a single description (`VB_Description`), so the getter's is emitted (or the setter's if there is no getter).

#### 3.6.1 Module properties

An accessor written at the top level of a file becomes a property of that file's module. You can write one getter and one setter with the same name (it cannot be declared together with a function or variable of the same name; `E0101`).

* **Files in `src/` (standard modules):** within the file it is read and written like a variable (`total`, `total = 3`, `total += 1`). From other files, either import the `export`ed one with `import { total } from "src/settings"`, or refer to it with the module name (`Settings.total`; §12.1.2). If only the getter is `export`ed, it is read-only from other files.
* **Files of sheets and `ThisWorkbook` (`objects/<code name>.ras`; §12.2) and form code-behind (`forms/<name>.ras`; §14.11.2):** it becomes a property of that sheet, workbook or form. The rules are the same as for functions in these files: within the file it is referred to by name alone (`count`), and an `export`ed one can also be referred to as `this.count`. From other files, an `export`ed one is referred to through the sheet's code name, the form's name, or a form instance (`Sheet1.count`, `Sheet1.count = 3`, `frmInput.count`, `new frmInput().count`). Each form instance has its own value.
* **Names:** as with functions, a property with the same name as a VBA function gets a trailing `_` in the generated VBA (§13.6). A name that is the same as a sheet or workbook member, or as a control on a sheet, cannot be used (`E0651`).
* **Macro and test generation:** an accessor does not enter the macro list (§12.4) or the debug-run entry points (§14.10), even if it has no arguments. It is also not a target of "Generate tests" (§14.12.10).

#### 3.6.2 Properties with arguments

Getters and setters can take arguments (both for classes and for modules). This corresponds to VBA's `Property` procedures with arguments (`Property Get Item(ByVal key As String) As Variant`).

* **Reading:** call it like a function (`obj.item("k")`, `item("k")`, `Sheet1.item("k")`). You cannot write `obj.item` without the arguments (`E0382`).
* **Assignment:** assign to the call form (`obj.item("k") = v`). Compound assignments such as `+=` and `++` / `--` can also be used (read with the getter, written with the setter; the receiver and argument expressions are evaluated once). The arguments are checked against the setter's arguments (excluding the value), and the value against the type of the setter's last argument.
* **Optional arguments:** as with functions, you can write `key?: string` or a default value. In VBA it becomes `Optional`, and in a `Property Let` it is placed before the value argument. In calls from RAS, the default value is embedded for an omitted argument (same as §3.3). Named arguments can also be used.
* **What can be assigned to in call form:** properties declared here, and those in §3.6.3. The return value of a function or method cannot be assigned to (`E0325`). `d[key] = value` on a `Scripting.Dictionary` / `Map` can be used as before.

**RAS code:**
```typescript
// src/settings.ras
let cache: int;
let names: string[] = ["", "", ""];

/** Total. */
export get total(): int {
    return cache;
}
export set total(v: int) {
    cache = v;
}

// Property with arguments: the last argument of the setter is the assigned value
export get label(i: int): string {
    return names[i];
}
export set label(i: int, value: string) {
    names[i] = value;
}

export function demo(ws: Excel.Worksheet, o: object) {
    total = 3;
    total += 1;
    label(0) = "x";
    label(0) += "y";
    ws.cells(1, 2) = total;      // §3.6.3: assignment to the value of a cell range
    o.prop(1) = label(0);        // §3.6.3: late binding
}

// src/main.ras
export function run() {
    Settings.total = Settings.total + 1;
    Settings.label(2) = "z";
}
```

**Output VBA code:**
```vba
' Settings.bas
' Total.
Public Property Get total() As Long
Attribute total.VB_Description = "Total."
    total = cache
End Property

Public Property Let total(ByVal v As Long)
    cache = v
End Property

Public Property Get label(ByVal i As Long) As String
    label = names(i)
End Property

Public Property Let label(ByVal i As Long, ByVal value_ As String)
    names(i) = value_
End Property

Public Sub demo(ByVal ws As Worksheet, ByVal o As Object)
    total = 3&
    total = total + 1&
    label(0&) = "x"
    label(0&) = label(0&) & "y"
    ws.Cells(1&, 2&) = total
    o.prop(1&) = label(0&)
End Sub

' Main.bas
    Settings.total = Settings.total + 1&
    Settings.label(2&) = "z"
```

#### 3.6.3 Assigning to properties with arguments on Excel / VBA objects and late-bound members

In VBA you can assign to a property with arguments, as in `ListBox1.Selected(i) = True`, `ws.Cells(1, 2) = x` and `obj.Prop(i) = v`. RAS lets you write the same form.

* **Members of `object` / `any` (late binding):** you can write `o.prop(i) = v` and, for the default member, `o(i) = v`. VBA looks up the property at run time. Any value can be assigned, and whether `Set` is used is decided by the value's type, as for other assignments (if the value is `any`, it is decided at run time; §2.3).
* **Host members that have type definitions:** the bundled type definitions (`.d.ras`) write both properties with arguments and methods as `Name(args): T`, so they cannot be told apart from the syntax. Only members marked `@property` in their doc comment can be assigned to (§16.1.2). Assigning to a call of an unmarked member is `E0325` (so that assignments to a method's return value are not overlooked). In the bundled type definitions, the following are marked.
  * MSForms: `list(index, column)` and `column(column, index)` of `ListBox` / `ComboBox`, and `selected(index)` of `ListBox`. The value is checked against the type of that property (`boolean` for `selected`, `any` for `list`). A form with all arguments omitted can also be assigned to (`this.lstItems.list = rows`).
  * `Scripting.Dictionary`: `d.item(key) = v` and the default member `d(key) = v` (the same as `d[key] = v`).
  * Excel: `range(...)`, `cells(...)`, `rows(...)` and `columns(...)`, which return a cell range (those of `Application`, `Worksheet` and `Range`, and the unqualified globals), and `item(...)`, `offset(...)`, `resize(...)` and the default member (`rng(1, 2)`) of `Range`. `ws.range(top, left, bottom, right)`, written with row and column numbers (§9.4.2), is the same.
* **Assigning to a property that returns a cell range:** as in VBA, `ws.cells(1, 2) = v` is an assignment to the default member (`Value`) of the returned cell range (the same result as `ws.cells(1, 2).value = v`). The value is checked against the type of `value` (`cellValue`), and `ws.Cells(1, 2) = v` is emitted to VBA as is, always without `Set`. A value of an object type cannot be assigned (`E0325`; VBA would need `Set`, but this property cannot be `Set`). `+=` and `++` can also be used (`ws.cells(1, 2) += 1`). The bulk transfer of cell values (§9) applies only to reads and writes written with `.value`, so inside loops it is better to write `.value`.
* A call to a property that returns an object other than a cell range (such as `workbooks.item(1)`) cannot be assigned to (write the member you assign to).
* **Project type definitions:** host members written in the project's own `.d.ras` can be assigned to in the same way if you write `@property` in their doc comment.

---

## 4. Anonymous functions (lambda expressions) and array operations

Anonymous functions are specialized for operating on arrays and collections (`map`, `filter`, `forEach`, `reduce`, `some`, `every`, `find`, `findIndex`, `sort`, etc.). Taking part of an array or string (the range `xs[1..^1]`) is covered in §4.5.

* **Syntax:** an arrow function `(x) => x * 2` or `(x: double) => { return x * 2; }`.
* **Capture restrictions (important):**
  * The only variables of the outer scope that an anonymous function can refer to are **immutable ones (`const` or read-only variables)**.
  * Modifying an outer variable inside an anonymous function is a compile error.
  * Exception: inside an event handler passed to `on` / `addEventListener` (§12.2.3), module variables (including variables of form and sheet files) can be modified. Event handlers normally hold state, and module variables are referred to as the variable itself rather than as a copy made at creation. Local variables of the enclosing function cannot be modified even in an event handler.

### 4.1 Transpilation specification (changed in v0.2)

Lambda expressions are converted with the following priority.

1. **Loop fusion (default):** when a lambda expression is written **directly as a literal** as the argument of an array method, no class is generated; it is expanded directly into a loop at the call site. A chain such as `arr.filter(...).map(...)` is fused into a single loop.
   * As in JavaScript, the index a callback receives is "the position within the array on which that method was called". Fusion does not change this. For the stage after a `filter` (the `i` in `arr.filter(f).map((x, i) => ...)`, or the result of `arr.filter(f).findIndex(g)`), it is the position among the elements that passed the filter. Only when the later stage uses the index are the elements that passed counted at each `filter`.
2. **Closure class (only when escaping):** only when the body cannot be identified at the call site, such as when the lambda is assigned to a variable, passed as a function argument, or becomes a return value, a class module (`RAS_Lambda_001.cls`) is generated as before.
   * Captured constants become public fields and are copied once at creation.
   * In arrow functions in the code-behind of a form and in the file of a sheet (`ThisWorkbook`), `this` represents that form (sheet or workbook) (the form that created the class is held in `Captured_Me`). Functions and variables of the form's code-behind refer to those of the form that created the class, not to the form name (the default instance). Referenced functions and variables are emitted as `Public`. VBA cannot place `Public` array or struct variables in an object module, so referring to an array or struct variable of a form or sheet file from inside an arrow function is an error (`E0642`). Constants have their values embedded.
   * The evaluation method is named `Apply`. It is called from the runtime (`RAS_Runtime.bas`) by late binding. `Invoke` cannot be used because it collides with the member name of `IDispatch` and causes a compile error in a class module ("This member identifier already exists in the object module").
   * The linter issues a hint (Information) that "this lambda is converted to a class and is therefore slow".

### 4.2 Conversion example (loop fusion)

**RAS code:**
```typescript
const base = 10;
let arr = [1, 2, 3];
let result = arr.map(x => x * base);
```

**Output VBA code:**
```vba
Public Sub Main()
    Dim base As Long
    Dim arr() As Long
    Dim result() As Long
    Dim ras_i1 As Long

    base = 10&
    ReDim arr(0 To 2)
    arr(0) = 1&: arr(1) = 2&: arr(2) = 3&
    If RAS_Len(arr) > 0 Then
        ReDim result(0 To UBound(arr))
        For ras_i1 = 0 To UBound(arr)
            result(ras_i1) = arr(ras_i1) * base
        Next ras_i1
    Else
        Erase result
    End If
End Sub
```

### 4.3 Conversion example (escaping lambda)

**RAS code:**
```typescript
const base = 10;
const f = (x: double) => x * base;
let result = applyAll(arr, f);
```

**Output VBA code (`RAS_Lambda_001.cls`):**
```vba
Public Captured_base As Long

Public Function Apply(ByVal x As Variant) As Variant
    Apply = x * Me.Captured_base
End Function
```

### 4.4 Host collections (added in v0.9)

Host (COM) collections such as `worksheets` / `workbooks` / `ws.shapes` / `Excel.Range` can also have their members processed with the same notation as arrays.

```typescript
const names = worksheets.filter(ws => ws.visible == xlSheetVisible).map(ws => ws.name);
worksheets.forEach((ws, i) => { ws.cells(1, 1).value = i; });
const data = thisWorkbook.worksheets.find(ws => ws.name == "Data");   // null if not found
```

* **Targets:** host types that have a default member (`(index: any): T`) and `count`. This is the same set that can be enumerated with `for...of`, and the element type is the default member's return type `T`.
* **Available methods:** `map` / `filter` / `forEach` / `reduce` / `some` / `every` / `find` / `findIndex`, and `toArray()`, which copies the members into an array. The callback's second argument is a 0-based running number (after a `filter`, the number among the members that passed the filter; §4.1).
* **The result is an array:** the result of `map` / `filter` / `toArray` is `T[]` (not a collection). From there on you can use array methods (`length` / `join` / `sort` / `slice`, etc.) as they are.
* **Type members take precedence:** if the host type has a member of the same name, that one is used (`range.find(...)` is Excel's `Range.Find`, and `range.sort(...)` is `Range.Sort`).
* **Element types:** `worksheets` / `book.worksheets` is `Excel.Sheets<Excel.Worksheet>` and `charts` is `Excel.Sheets<Excel.Chart>`, so the sheet's members are completed for the callback's argument. `sheets`, which also includes chart sheets, is `Excel.Sheets` (the elements are `object`), and its members use late binding.
* **Transpilation specification:** the loop fusion of §4.1 is performed over `For Each`. No array is created (except for the results of `map` / `filter` / `toArray`). A collection obtained through a chain of properties (`book.worksheets`) is evaluated only once. The running number is counted only when the callback receives it.
* **Modification during enumeration:** because the enumeration is done directly with `For Each`, you must not modify the collection being enumerated (adding or deleting sheets, etc.) inside the callback. If you need to modify it, copy it with `toArray()` first and then process it (`worksheets.toArray().forEach(ws => ws.delete())`).

**RAS code:**
```typescript
const names = worksheets.filter(ws => ws.visible == xlSheetVisible).map(ws => ws.name);
```

**Output VBA code:**
```vba
Dim names_() As String
Dim ras_e As Worksheet
Dim ras_n As Long

ras_n = 0&
If Worksheets.Count > 0& Then
    ReDim names_(0 To Worksheets.Count - 1&)
    For Each ras_e In Worksheets
        If ras_e.Visible = xlSheetVisible Then
            names_(ras_n) = ras_e.Name
            ras_n = ras_n + 1&
        End If
    Next ras_e
End If
If ras_n = 0& Then
    Erase names_
ElseIf ras_n <= UBound(names_) Then
    ReDim Preserve names_(0 To ras_n - 1&)
End If
```

### 4.5 Ranges and positions from the end (`..` / `^`) (added in v0.9)

With the same notation as C#, you can take part of an array or string and refer to positions counted from the end.

```typescript
const last = xs[^1];          // the last element (xs[xs.length - 1])
const body = xs[1..^1];       // a copy without the first and last elements
const head = s[..3];          // the first 3 characters (s.slice(0, 3))
for (const i of 0..n) { }     // i = 0, 1, ..., n - 1
const odd = xs[1..].step(2);  // the 1st, 3rd, 5th, ... elements (0-based)
const rev = xs.toReversed();  // a reversed copy (xs is unchanged)
const t = m.transpose();      // a copy of a 2-D array with rows and columns swapped (t[c][r] is m[r][c])
```

* **`^n` (position from the end):** `xs[^n]` is `xs[xs.length - n]`. `^1` is the last element, and `^0` is the position after the end (meaningful only as the end of a range). It can be written as an array or string index and as the ends of a range. Assignment (`xs[^1] = v`, `xs[^1] += 1`) is also possible. For a 2-D array it can be written for either the row or the column (`a[^1][0]`, `a[r][^1]`). Pointing outside the array causes run-time error 9, like other indexes (for strings, error 5, as with `Mid$`).
* **Negative indexes do not count from the end:** `xs[-1]` is outside the array as before (run-time error 9). To count from the end, write it with `^`.
* **`a..b` (range):** from `a` up to just before `b` (`b` is not included). Either end can be omitted (`..b` is from the start, `a..` is to the end, and `..` is everything). The ends can be written with `^n`.
  * **Index ranges:** `xs[a..b]` returns a new array, and `s[a..b]` returns a string. The original array is unchanged (a value-type copy; struct elements are copied too). The range is clamped to the array (as with JavaScript's `slice` and VBA's `Left$`, the excess is ignored, and if `a >= b` the result is empty). A negative `a` / `b` is treated as 0 (unlike `slice`, it does not count from the end). It can be used only with 1-D arrays and strings, and not for cutting rows out of a 2-D array or with `Map`, tuples, or host collections (`E0386`). A range cannot be assigned to.
  * **Ranges in `for...of`:** `for (const i of a..b)` becomes `For i = a To b - 1`. If `a` is omitted it is 0. The end cannot be omitted, and `^` cannot be used. `b` is evaluated once at the start. The loop variable's type is `int` (`long` if an end is `long`). If the loop variable is assigned to in the body (`let`), the variable becomes a copy of a hidden counter, and the assignment does not affect the next iteration (same as JavaScript).
  * **Where it can be written:** a range can be written only inside an index and as the target of `for...of`. It cannot be put into a variable or passed as an argument (`E0386`).
  * **Precedence:** `..` is weaker than all operators. `xs[0..n - 1]` is `0..(n - 1)`, and `xs[c ? 1 : 2..]` is `(c ? 1 : 2)..`. As in C#, `^` binds with the strength of a unary operator, so an expression needs parentheses (`xs[^(i + 1)]`; `xs[^i + 1]` is `(^i) + 1` and is an error).
* **`step(n)`:** a new array that collects every `n`th element from the start (Python's `xs[::n]`). `n` must be 1 or more (a constant of 0 or less is `E0386`; at run time, error 5). Combined with a range it is `xs[1..].step(2)`, and for reverse order `xs.toReversed().step(2)` (Python's `xs[::-2]`).
* **`toReversed()`:** a new array in reverse order. As in JavaScript, `reverse()` sorts the array itself (the return value is `void`). Ranges, `step`, `slice` and `toReversed` all return a new array and do not change the original.
* **`transpose()` (2-D arrays):** returns a new 2-D array with rows and columns swapped (if `m` has `r` rows and `c` columns, the result has `c` rows and `r` columns, and `t[j][i]` is `m[i][j]`; the same as Excel's `TRANSPOSE`). The original array is unchanged. The type is the same `T[][]` as the original (`cellValue[][]` from `toArray()` stays `cellValue[][]`). For an empty array (0 columns), the result is an empty array. Unlike `Application.Transpose` (`WorksheetFunction.Transpose`), there is no limit on the number of elements (65,536), no conversion to 1-D, and no conversion to a `Variant` array.
* **Transpilation specification:** ranges, `step` and `toReversed` are expanded, like `slice`, into a copy using `ReDim` and `For` (not into a function call; they can also be used on arrays of structs). `transpose()` is expanded into `ReDim t(0 To columns - 1, 0 To rows - 1)` and a double `For` copy (`t(j, i) = m(i, j)`) (rows is `RAS_Len`, columns is `RAS_Len2`; if columns is 0, `Erase`). In variable initialization and assignment, it is created directly in the variable. The ends are computed with `RAS_ClampRange` (clamped to 0 through the length). A string range uses the runtime's `RAS_StrRange`, `xs[^n]` becomes `xs(RAS_Len(xs) - n)`, and `s[^n]` becomes `Mid$(s, Len(s) - n + 1, 1)`.

**RAS code:**
```typescript
function report(xs: int[], s: string) {
    const last = xs[^1];
    const body = xs[1..^1];
    for (const i of 0..body.length) {
        console.log(i, body[i]);
    }
    console.log(last, s[..^1]);
}
```

**Output VBA code:**
```vba
Private Sub report(ByRef xs() As Long, ByVal s As String)
    Dim last As Long
    Dim body() As Long
    Dim ras_t1 As Long
    Dim ras_t2 As Long
    Dim ras_t3 As Long
    Dim ras_i As Long
    Dim i As Long
    Dim ras_y1 As Long

    last = xs(RAS_Len(xs) - 1&)
    ras_t1 = RAS_Len(xs)
    ras_t2 = RAS_ClampRange(1&, ras_t1)
    ras_t3 = RAS_ClampRange(ras_t1 - 1&, ras_t1) - ras_t2
    If ras_t3 > 0& Then
        ReDim body(0 To ras_t3 - 1&)
        For ras_i = 0 To ras_t3 - 1&
            body(ras_i) = xs(ras_t2 + ras_i)
        Next ras_i
    Else
        Erase body
    End If
    For i = 0 To RAS_Len(body) - 1&
        Debug.Print CStr(i) & " " & CStr(body(i))
        ras_y1 = ras_y1 + 1&
        If (ras_y1 And ras_yieldMask) = 0& Then RAS_Yield
    Next i
    Debug.Print CStr(last) & " " & RAS_StrRange(s, 0&, Len(s) - 1&)
End Sub
```

### 4.6 VBA arrays held in `any` (multiple indexes, `redim` / `redimPreserve` / `erase`) (added in v0.9)

RAS arrays (`T[]` / `T[][]`) are 0-based, and RAS manages their size (§13.3). Hand-written VBA, on the other hand, puts arrays into a `Variant` and uses them with arbitrary lower bounds and multiple dimensions (`ReDim a(1 To n, 1 To 3)`, `v(i, j)` after `v = Range("A1:C10").Value`, `LBound(v, 2)`). So that such code can be written as it is, there is a notation for handling an array held in `any` (VBA's `Variant`) with the same indexes as VBA. For newly written code, use typed arrays (`T[]`) and `range.toArray()`.

```typescript
function fillTable(rows: int, cols: int): any {
    let t: any;
    redim(t, 1, rows, 1, cols);               // ReDim t(1 To rows, 1 To cols)
    for (let r = 1; r <= rows; r++) {
        t[r, 1] = r;                          // t(r, 1) = r
        t[r, cols] = t[r, 1] * 2;
    }
    redimPreserve(t, 1, rows, 1, cols + 1);   // ReDim Preserve t(1 To rows, 1 To cols + 1)
    return t;
}
```

```vba
Private Function fillTable(ByVal rows_ As Long, ByVal cols As Long) As Variant
    Dim t As Variant
    Dim r As Long
    Dim ras_t1 As Variant
    Dim ras_y1 As Long
    Dim ras_t2 As Variant

    ReDim t(1 To rows_, 1 To cols)
    For r = 1 To rows_
        t(r, 1) = r
        RAS_Assign ras_t1, t(r, 1) * 2&
        If IsObject(ras_t1) Then
            Set t(r, cols) = ras_t1
        Else
            t(r, cols) = ras_t1
        End If
        ras_y1 = ras_y1 + 1&
        If (ras_y1 And ras_yieldMask) = 0& Then RAS_Yield
    Next r
    ReDim Preserve t(1 To rows_, 1 To cols + 1&)
    RAS_Assign ras_t2, t
    If IsObject(ras_t2) Then
        Set fillTable = ras_t2
    Else
        fillTable = ras_t2
    End If
End Function
```

* **Multiple indexes `v[i, j]`:** write the indexes separated by commas (`v[i, j]`, `v[i, j, k]`). This becomes VBA's `v(i, j)`. It can be used for reads, assignments and compound assignments (`v[i, j] = x`, `v[i, j] += 1`). The indexes are passed as written (no adjustment to 0-based, the same as `v[i]` on `any`). The indexes of a compound assignment are evaluated only once.
  * It can be used only on types whose index can be referenced through late binding (`any`, `cellValue`, `object`). The result type is `any` (an element of `cellValue` is `cellValue`).
  * Writing comma-separated indexes on a typed array, tuple, `Map` or string is an error (`E0417`). An element of a 2-D array `T[][]` is written `a[r][c]`.
* **`redim(a, lower, upper, …)`:** `ReDim a(lower To upper, …)`. Puts into `a` a new array (`Variant()`) with indexes in that range. The elements are `Empty` (`null` in RAS; `a[i] == null`). Write the lower and upper bounds (both inclusive; `int`) two per dimension (1 to 60 dimensions). Whatever value `a` held before is discarded.
* **`redimPreserve(a, lower, upper, …)`:** `ReDim Preserve a(…)`. Changes the size while keeping the elements. As in VBA, only the range of the last dimension can be changed, and the number of dimensions cannot be changed (run-time error 9). The elements are kept in order from the start (changing the lower bound shifts the indexes). It can also be used on arrays from `array(...)` and `split(...)`, and on a multi-cell `range.value`. It cannot be used on a variable that does not hold an array (such as `Empty`) (run-time error 13).
* **`erase(a)`:** `Erase a`. Discards the array's elements and index ranges. `isArray(a)` stays `true`, `lBound` / `uBound` and index references cause run-time error 9, and `for...of` causes run-time error 92 (it can be used again once you `redim` it).  It cannot be used on a variable that does not hold an array (run-time error 13).
* **First argument:** a variable of type `any` that can be assigned to: a local variable, an argument (including `byref`), a module variable, or a class field (`this.f`). A `const` variable is not allowed (`E0323`). Expressions, array elements, properties and host members are not allowed (`E0418`). A typed array (`T[]`) is also not allowed (`E0418`; extend it with `push` or recreate it with `new Array<T>(n)`, and empty it with `clear()`). An odd number or zero of bounds is also `E0418`.
* **Used as statements:** none of the three returns a value (`void`). Using one as a value is an error (`E0370`).
* **Built-in functions:** `lBound(a)` / `uBound(a, 2)` (dimensions start at 1), `isArray(a)` and `typeName(a)` (`"Variant()"`) can be used as they are. `for (const x of a)` becomes `For Each`, and visits the elements of all dimensions in the order in which the first index advances first (`a[1, 1]`, `a[2, 1]`, …, `a[1, 2]`, …).
* **Arrays as values:** a VBA array is a value. Assignment to an `any` variable (`const b = a`), an `any` argument (`ByVal … As Variant`), and a function return value become a copy of the array (the `RAS_Assign` in the generated code does `Set` for an object and an assignment = copy otherwise). To receive the result of modifications made in the callee, use a `byref` argument. Objects placed in elements remain references.
* **Fields of other objects:** `obj.grid[i, j] = x` (assignment to an element of an array held in a field of an object other than `this`) does not change the original array, because VBA writes to a copy of the field's value. Modify it inside a method of that class (`this.grid[i, j] = x`), or take it out into a variable, modify it, and put it back.
* **Cell values:** a multi-cell `range.value` (`cellValue`) is a 1-based 2-D array in VBA. After `const v: any = Excel.errorToNull(ws.range("A1:C10").value)`, you can write `v[1, 1]`, `lBound(v, 2)` (= 1) and `uBound(v, 1)`. `range.toArray()` is a 0-based RAS array (§9.2.1), and even when put into `any` it stays 0-based (`a[0, 0]`). An array created with `redim` can be written with `range.value = a` (a 2-D array as rows and columns, a 1-D array as one row).
* **Debug run (JavaScript runtime, §14.10):** an array created with `redim` behaves as a value that has a lower and upper bound for each dimension (there is no limit on the number of dimensions). Index references, `lBound` / `uBound`, `isArray`, `typeName`, `for...of`, copying through assignment or an `any` argument, `Excel.errorToNull`, writing to `range.value`, and `toEqual` in tests are supported. The run-time error numbers (9, 13, 92) also match VBA. A multi-cell `range.value` / `value2` / `formula` in the Excel stand-in (and when connected to Excel) can be used as a 1-based 2-D array with `v[i, j]`, `lBound` / `uBound`, `for...of` and `redimPreserve`. Differences from VBA:
  * Passing an array created with `redim` to host members other than `range.value` (and the arguments of formulas and `WorksheetFunction`), such as the `list` of a list box, is not supported.
  * VBA keeps the array from `split(...)` (`String()`) as `String()` even after `redim` / `redimPreserve`. In a debug run the element type is not distinguished, and new elements are `null` (`""` in VBA).
  * Putting a typed 2-D array (`T[][]`) into `any` and then calling `redimPreserve` on it is not supported (it is treated as 1-D).

---

## 5. Error handling

Based on TypeScript's `try ... catch ... finally`, it expresses VBA's `On Error GoTo` and `On Error Resume Next` safely.

### 5.1 Standard exception catching (abort type)

`catch (e)` is converted into an `On Error GoTo` label jump, and the `try` block is aborted at the point where the error occurs.

* `e` is of type `RAS_Error` (with `code`, `description`, `source`, `rasFile` and `rasLine`). The contents of `Err` are copied on entering the catch.
* **Leaving the handler correctly (avoiding a trap):** in VBA, if processing continues from within an error handler without a `Resume`, the "handler running" state remains and later errors are not caught. After the catch body runs, the compiler always releases the handler state with `Resume RAS_EndTry_N` before rejoining the subsequent processing.
* **Multiple `try`s and nesting within one procedure:** VBA has only one valid handler per procedure, so one procedure-wide handler `RAS_Handler:` is generated and dispatches on the current try identifier `ras_tryId` with a `Select Case`. On leaving an inner try, it returns to the outer try's identifier.
* **`throw`:** `throw new Error("msg")` becomes `Err.Raise vbObjectError + 513, <source>, "msg"`. `throw e;` (rethrow) calls `Err.Raise` with the saved number and description.

### 5.2 Error-ignoring block (forced-through type: `On Error Resume Next`)

A special syntax in which only a `resume;` statement is written in the `catch` block.

* **Linter constraint:** it is an error if there are other statements inside `catch { resume; }`.
* **Transpilation specification:** `On Error Resume Next` at the start of the `try`, and always `On Error GoTo 0` at the end (if there is an outer try, the outer handler is set again).

**RAS code:**
```typescript
try {
    let ws = worksheets("NonExistent");
    ws.activate();
} catch {
    resume;
}
```

**Output VBA code:**
```vba
On Error Resume Next
Set ws = Worksheets("NonExistent")
ws.Activate
On Error GoTo 0
```
(`Dim ws As Object` is hoisted to the start of the procedure; §13.1)

### 5.3 `finally` and `using`

* `finally` is converted using `GoTo RAS_Finally_N` and an "exit reason" variable on each exit path, so that it runs on every path: normal completion of the `try`, `return`, leaving the block via `break`/`continue`, and an uncaught error. After the finally runs, depending on the exit reason, it performs `Exit Function`, rethrowing to the outer handler, etc.
* `using x = expr;` (the Explicit Resource Management syntax of TS 5.2) is adopted. It is syntactic sugar for a `try/finally` that calls `x.dispose()` at the end of the scope. It is mainly used for the application state control of §10.

---

## 6. Main validation rules of the linter (static analysis)

It validates in real time in the editor and emits `Diagnostic`s.

1. **Syntax errors**
2. **Reassignment to `const` is forbidden**
3. **Lambda capture violations**
4. **Purity check of `resume` blocks**
5. **Passing a literal to `byref` is forbidden**
6. **(Added) Collision of identifiers that differ only in case:** VBA is case-insensitive and the VBE rewrites the case of identifiers across all modules, so having both `foo` and `Foo` is an error (§13.6).
7. **(Added) Collision with VBA reserved words and built-in names:** a warning that it will be renamed automatically (§13.6).
8. **(Added) Recursive or non-expandable `inline` functions:** a directly or indirectly recursive `inline` function is an error.
9. **(Added) Dependence on unqualified `range` / `cells` / `activeSheet`:** a warning (§13.4).
10. **(Added) Use of `.select()` / `.activate()` / `selection`:** information (performance and stability).
11. **(Added) Characters that cannot be represented in the code page:** information that they were escaped automatically (§13.7).
12. **(Added) Predicted violation of VBA structural limits:** the 64 KB procedure limit, the 24 line-continuation limit, etc. (§13.8).
13. **(Added) Visualization of optimizations:** places where inline expansion, bulk transfer and loop fusion were applied or could not be applied are shown with a Hint and CodeLens (with the reason).
14. **(Added in v0.9) Spelling of host names:** writing Excel / VBA / Office members and globals in the VBA spelling (`ws.Cells`, `MsgBox`) gives a warning (`W0304`). The meaning does not change, and `ras check --fix` and the quick fix rewrite them to camelCase (§15.3.1).
15. **(Added in v0.9) `typeof` comparison:** comparing with a JavaScript type name, as in `typeof x == "string"`, gives a warning (`W0312`). `typeof` returns the same name as VBA's `TypeName` (§2.6.4).
16. **(Added) Use of a cell value (`cellValue`):** using a `cellValue` value, which may be an error value (such as `#N/A`), in a comparison, an operation, a condition, a type conversion, or an assignment to something other than `cellValue` without narrowing it with `isError()` or the like gives a warning (`W0313`). This is because VBA raises run-time error 13 (type mismatch) only when the value is an error value (§2.6.6).

---

## 7. Toolchain architecture (changed in v0.2)

### 7.1 Overall structure

```
┌──────────────── VS Code ────────────────┐
│ ras-vscode (thin extension)             │
│  - TextMate Grammar (TS-derived)        │
│  - the ras.path setting names the binary│
│  - just launches `ras lsp --stdio`      │
└──────────────┬──────────────────────────┘
               │ LSP (JSON-RPC over stdio)
┌──────────────▼──────────────────────────┐
│ ras (single binary)                     │
│  parser → resolver → typecheck → HIR    │
│  → optimization (§8, §9, §4) → VBA lowering │
│  → emitter (.bas/.cls/document modules) │
│  LSP server / watch / sync client       │
└──────────────┬──────────────────────────┘
               │ shared memory (MMF) + COM notification (§14.1 to 14.8)
               │ * if the workbook is closed, reads/writes the .xlsm directly (§14.9)
┌──────────────▼──────────────────────────┐
│ Excel  ─ RASBridge.xlam (sync add-in)   │
│        ─ target workbook (.xlsm)        │
└─────────────────────────────────────────┘
```

### 7.2 Implementation language

* **Implemented in Rust (decided).** Reasons:
  * A single binary with no runtime dependency is easy to produce (Windows x64 / arm64, and Linux / macOS built from the same source for CI).
  * The Win32 APIs needed for sync (`CreateFileMappingW`, event objects) and COM (obtaining Excel through the ROT, `IDispatch` calls) can be handled directly with the `windows` crate.
  * Responsiveness of the LSP, which assumes incremental analysis.
* **Parser:** a hand-written recursive descent parser (emphasizing error recovery and, for the LSP, position information and subtree reuse). The Chevrotain proposal of v0.1 is not adopted.
* **Libraries adopted and reference implementations:** see §17.
* **Platforms:** distribution targets Windows (x64 / arm64). Live sync (§14.1 to 14.8) is Windows-only. Build, check, LSP and offline writing (§14.9) depend on neither Excel nor Win32, so they also run on Linux for CI.

### 7.3 CLI

| Command | Description |
|---|---|
| `ras init` | Generates `ras.toml` and a scaffold. For the empty workbook of `--workbook`, the font of the "Normal" style is chosen, as Excel does for a new workbook, according to the PC's display language (for Japanese, Yu Gothic 11) |
| `ras check [--fix]` | Type check and lint only. `--fix` writes warnings that can be fixed mechanically (§6 rule 14) back to the source and then checks |
| `ras build [--release]` | Outputs the VBA files to `build/`. `--release` defaults the optimization level to `-O2` |
| `ras watch` | Incremental build plus live sync while watching for changes |
| `ras sync [--pull]` | Syncs with Excel once (`--pull` is the Excel → local direction) |
| `ras pack [<book>]` | Rewrites the VBA project inside the workbook file directly, without starting Excel (§14.9). `--via-excel` switches to writing through an invisible Excel |
| `ras unpack [<book>]` | Extracts the VBA source from the workbook file into `vba/`, without starting Excel (§14.9) |
| `ras lsp --stdio` | Starts as an LSP server (called from the VS Code extension) |
| `ras setup` | The "Trust access to the VBA project object model" setting (sets the registry value `AccessVBOM` with the user's consent) and installation of RASBridge |
| `ras typegen <TypeLib>` | Generates RAS type definitions (`.d.ras`) from a COM type library |
| `ras fmt` | Formatter |
| `ras test [<file>...]` | Runs the tests in `test/` (§14.12). By default it runs on the Excel stand-in without using Excel, and `--excel` runs against the real Excel. `--reporter json` outputs the results as JSON |
| `ras run [<Module.proc>]` | Runs a function without Excel and shows the output, errors and changed cells (§14.13). `--json` outputs the result as JSON |
| `ras book dump [<book>]` / `ras book diff <before> <after>` / `ras book view [<book>]` | Outputs the contents of a workbook as text, compares two workbooks, and shows it as a grid (§14.14) |
| `ras sheet add` / `copy` / `remove` / `rename` / `list` | Adds, copies, deletes and renames sheets, changing the workbook and the files in `objects/` together (§14.16) |
| `ras explain [<code>]` / `ras cheatsheet` | Shows the explanation of an error or warning code (§14.15) and the syntax cheat sheet |

### 7.4 Responsibilities of the VS Code extension (minimal)

* It only launches the binary given by the `ras.path` setting (searched for on PATH when unset) and connects to it as an LSP client.
* All commands are delegated to the LSP's `workspace/executeCommand`: "Show generated VBA", "Sync now", "Add sheet", "Copy sheet", "Delete sheet", "Rename sheet" (§14.16), "Open in Excel", "Run macro", "Run form in Excel".
* The status bar shows the sync state (target workbook, number of unsynced items, drift warnings).
* IntelliSense (member lists, quick info, parameter info, etc.) is all provided by the LSP server side (`ras lsp`), and the extension has no implementation of its own (§16).

### 7.5 Output layout (build artifacts)

* One module per `.ras` file (§12.1.1). Files in `src/` become standard modules (`.bas`), and files in `objects/` (§12.2) become the code of sheet and `ThisWorkbook` modules (`build/<code name>.doccls`)
* A `.cls` for each `class` declaration
* The initialization calls added to `ThisWorkbook` (§12.3)
* The `RAS_Lambda_XXX.cls` files for escaped lambdas
* The runtime library `RAS_Runtime.bas` (only the functions actually used are emitted, via tree shaking)
* Source maps `build/*.rasmap`

---
