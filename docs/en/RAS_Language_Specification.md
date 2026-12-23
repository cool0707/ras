# RAS Language Specification (Draft v0.9)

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

### 2.1 Basic data types and their VBA counterparts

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
* **`%`:** For integers, VBA's `Mod` (the sign follows the dividend, matching C#); if a real number is involved, the runtime `RAS_FMod`. `RAS_FMod` is the exact remainder, like C's `fmod` and JavaScript's `%`: it does not compute `a / b`, so a large quotient does not overflow (`1e308 % 1e-10`).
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
* **Default type arguments:** A type parameter of a class or interface can have a default type argument written as `T = type`. A type written with the type arguments omitted becomes that type argument (`Sheets` in `interface Sheets<T = Worksheet | Chart>` is `Sheets<Worksheet | Chart>`). Type parameters after one with a default type argument also need default type arguments (`E0171`). They cannot be written on type parameters of functions (the type arguments are inferred from the arguments).
* **Code size warning:** A warning is issued when the number of implementations emitted from one generic definition exceeds the threshold (default 16). The size limits of procedures and modules after expansion are checked by the rules in §13.8.
* **Lambdas:** Lambdas that are turned into classes inside a generic function (§4.1) are also emitted as separate classes for each combination of type arguments.

### 2.5 Structs, object literals, tuples, and destructuring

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
* **Array fields with a size:** an array field whose doc comment says `@bounds lower upper` (one pair for each dimension) is an array of that size (`/** @bounds 0 3 */ ax: short[];` is `ax(0 To 3) As Integer` of a VBA `Type`, `/** @bounds 1 3 0 1 */ cells: int[][];` is `cells(1 To 3, 0 To 1) As Long`). A value of the struct is made with it, and a copy copies the array too. The take-over of a VBA `Type` (§14.7.4) writes this.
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

### 2.6 Union types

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
* **One class:** Members the type library declares as returning Object whose object is always of one class (`ChartObjects.item`, `OLEObjects.item`, `FormatConditions.add`) are typed with that class (`Excel.ChartObject` and so on).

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
* **Warning (`W0315`):** A cell also holds text people typed ("twelve" in a column of quantities, "TBD" in a column of dates). VBA's `CInt` / `CLng` / `CLngLng` / `CLngPtr` / `CByte` / `CSng` / `CDbl` / `CCur` / `CDec` raise run-time error 13 on text that is not a number, and `CDate` on text that is not a date, so a conversion of a cell's value without a check is warned about. It applies when the argument is a `cellValue` value, or a local variable initialized with one (or with the `any` / `string` result of a function given one, such as `Excel.errorToNull(…)` or `trim(…)`), also after `isError()` has narrowed it to `any`. There is no warning when the same function checks the same expression with `isNumeric(…)` (`isDate(…)` for `cDate`) or `typeof`. Besides the explicit conversions, an implicit conversion of the same value is warned about: given to a variable of a number's type (`byte`, `short`, `int`, `long`, `float`, `double`, `currency`, `decimal`) or `date` (a declaration with a type annotation, an assignment) or to an argument of the project's own function (`const n: int = v`; VBA converts it as `CInt` does and raises the same run-time error 13). `W0313` is not given for the same argument (`W0315` covers it). No warnings are issued in test files.

```typescript
const v = ws.range("A1").value;          // v: cellValue
if (v == "Done") { ... }                  // warning W0313 (a run-time error for #N/A)
if (isError(v)) return;
if (v == "Done") { ... }                  // v: any. No warning
const n = cLng(v);                       // warning W0315 (a run-time error for "twelve")
const m: int = v;                        // warning W0315 (so is the implicit conversion)
if (isNumeric(v)) total += cLng(v);      // no warning

const rows = Excel.errorToNull(ws.range("A1:C9").toArray());   // any[][]
const price = Excel.errorToNull(ws.cells(r, 3).value) ?? 0;

function lookup(code: string) {          // the return value is inferred as cellValue
    return application.vLookup(code, Sheet2.range("A:C"), 3, false);
}
```

### 2.7 Excel formulas (`` fx`…` ``)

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

### 2.8 Regular expression literals (`/…/`)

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
* **Pattern:** The characters written between `/` and `/` are passed to `pattern` as is. Unlike string literals, `\` is not doubled (`\d`). A `/` in the pattern is written `\/` (it can be written as is inside `[…]`). The syntax is that of `VBScript.RegExp` (lookbehind `(?<=…)` / `(?<!…)`, named groups `(?<name>…)` and `\k<name>`, Unicode properties `\p{…}`, and any `(?…` other than `(?:` `(?=` `(?!` cannot be used: they are a compile error, because VBA raises run-time error 5017 on them while the JavaScript of a debug run accepts them). A literal is written on one line.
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
5. **Receivers of type `any` / `object`:** since the static type is unknown, extension methods are not resolved (the call becomes a late-bound member call). If an extension method of the same name is in scope, an "extension method is not used" warning is issued. A string method (`trim`, `includes`, `split` and so on, except `toString`) written on a receiver of type `any` / `cellValue` is also a member call of the value rather than the string method, and run-time error 424 when the value is a string, so it gives a warning (`W0307`; give it the type: `(strConv(s, vbNarrow) as string).trim()`).
6. **`null` receiver:** even when an object-typed receiver is `Nothing`, the call is made (same as C#). Inside the extension method you can test `this == null`.

#### 3.2.4 Standard library

* Array methods such as `map` / `filter` / `forEach` / `reduce`, string methods (`trim`, `padLeft`, `startsWith`, etc.), and the Range `toArray` / `fromArray` (§9.4) are defined as extension methods of the standard library. They are resolved by the same mechanism as user-defined extension methods, and the loop fusion of §4 is performed as a compiler built-in optimization for them.
* The standard library's extension methods are imported implicitly. If a user-defined extension method with the same name and signature is in scope, the user-defined one takes precedence (with a warning).
* **RAS standard library (written in RAS):** the extension methods for Range, sheets and workbooks (§9.5) and for strings and arrays (§15.4.1, §15.4.2) are written in RAS modules bundled with the compiler (`ras_range` / `ras_sheet` / `ras_book` / `ras_text` / `ras_array`, in files such as `crates/ras-compiler/stdlib/ras_range.ras`). An `export`ed extension method can be used in any module without an import.
  * **Priority:** type members (such as Excel's `Range.Find`) take highest priority, then the module's own and imported extension methods, and finally the extension methods of the RAS standard library. If the project has an extension method of the same name (such as `lastRow(this: Excel.Worksheet)`), that one is called without a warning.
  * **Output:** only the functions that are used (and the functions they call) are emitted, into one module per library (`RAS_Range`, `RAS_Sheet`, `RAS_Book`, `RAS_Text`, `RAS_Array`; `Option Private Module`). The VBA procedure name is `RAS_` followed by the name with its first letter capitalized (`ws.findAll(…)` → `RAS_Sheet.RAS_FindAll(ws, …)`). This is so that no procedure is created with the same spelling as an Excel member (`Find`), which would make the VBE rewrite the case of `.Find` throughout the project. `path` / `fs` / `csv` / `json` / `xml` (§15.4.3 to §15.4.7) are modules of the RAS standard library that you use via `import`, and they are emitted into `RAS_Path`, `RAS_Fs`, `RAS_Csv`, `RAS_Json` and `RAS_Xml`. To distinguish functions of the same name in two libraries, the procedure names of `csv` / `json` / `xml` include the library name (`csv.parse` → `RAS_Csv.RAS_CsvParse`, `json.parse` → `RAS_Json.RAS_JsonParse`). The `XmlNode` of `xml` becomes the class module `XmlNode`.
  * **Debug run (§14.10):** the same RAS code is converted to JavaScript and run. In a debug run without Excel, it works on the members of the Excel stand-in (§14.10.8).

### 3.3 Named arguments

An argument can be passed in the form `argumentName: value`. Use it to skip over optional arguments (those with a default value or with `?`) and specify only a later argument.

* **Syntax:** write `name: expr` inside the argument list. It can be mixed with unnamed (positional) arguments, but a positional argument cannot follow a named one (`f(1, c: "z")` is allowed; `f(a: 1, 2)` is not). Named arguments may appear in any order among themselves.
* **Calls where it can be used:** declared functions, methods, constructors (`new`), extension methods, Excel / VBA members and global functions (the argument names in `.d.ras`), and default members. Write the argument name exactly as declared (case-sensitive; Excel / VBA argument names are also camelCase: `lookAt`, `matchCase`).
* **Late binding:** it can also be written in a member call on a value of type `any` / `object` (`sheet.select(replace: false)`). Since there is no declaration, no reordering is done; it is emitted as a VBA named argument (`sheet.select replace:=False`), and VBA looks up the argument by name at run time (a wrong name causes run-time error 448; Excel's error 1004 for Excel's objects). Do not write a positional argument after a named one. Running as JavaScript (the stand-in of `ras run` / `ras test`, and the debug run that drives Excel through COM) looks the arguments up by name too (by the parameter names of the function for the stand-in and RAS classes, as `IDispatch` named arguments for COM objects; a wrong name gives the same errors).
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

### 3.5 Variadic arguments (`...rest: any[]`)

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

### 3.6 Accessors (properties: `get` / `set`)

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

* **How `sort` / `indexOf` / `includes` compare:**
  * `sort()` / `sort((a, b) => …)` is a stable sort (as in JavaScript, equal elements keep their order). The runtime `RAS_Sort` / `RAS_SortBy` is a merge sort, which never reads outside the array even when the comparison function is inconsistent (`() => -1`). Debug runs sort by the same steps, so such a comparison gives the same order there too.
  * `indexOf(x, from)` / `includes(x, from)` compare elements as `==` on a union (`RAS_UnionEq`, §2.6.2): values of different kinds are not equal (`null` is not equal to `0` or `""`), and an error value (`#N/A` and the like) does not raise a run-time error. A negative `from` counts from the end, as in JavaScript.
* **Empty arrays of `any[]`:** An `any[]` lives in a `Variant` (§9.2.1). `[]` and a declaration without an initial value become an empty array (`Array()`), because `ReDim Preserve` of `push` on `Empty` is run-time error 13.

### 4.1 Transpilation specification

Lambda expressions are converted with the following priority.

1. **Loop fusion (default):** when a lambda expression is written **directly as a literal** as the argument of an array method, no class is generated; it is expanded directly into a loop at the call site. A chain such as `arr.filter(...).map(...)` is fused into a single loop.
   * As in JavaScript, the index a callback receives is "the position within the array on which that method was called". Fusion does not change this. For the stage after a `filter` (the `i` in `arr.filter(f).map((x, i) => ...)`, or the result of `arr.filter(f).findIndex(g)`), it is the position among the elements that passed the filter. Only when the later stage uses the index are the elements that passed counted at each `filter`.
2. **Closure class (only when escaping):** only when the body cannot be identified at the call site, such as when the lambda is assigned to a variable, passed as a function argument, or becomes a return value, a class module (`RAS_Lambda_001.cls`) is generated as before.
   * Captured constants become public fields and are copied once at creation.
   * In arrow functions in the code-behind of a form and in the file of a sheet (`ThisWorkbook`), `this` represents that form (sheet or workbook) (the form that created the class is held in `Captured_Me`). Functions and variables of the form's code-behind refer to those of the form that created the class, not to the form name (the default instance). Referenced functions and variables are emitted as `Public` (a `private` method of a class called as `this.helper()` from an arrow function is emitted as `Public` too). VBA cannot place `Public` array or struct variables in an object module, so referring to an array or struct variable of a form or sheet file from inside an arrow function is an error (`E0642`). Constants have their values embedded.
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

### 4.4 Host collections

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

### 4.5 Ranges and positions from the end (`..` / `^`)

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
* **Row-wise methods of 2-D arrays:** `map`, `filter`, `forEach`, `reduce`, `some`, `every`, `find` and `findIndex` of a 2-D array (`T[][]`) pass the callback one row at a time (a copy, `T[]`). `filter` returns a 2-D array of the rows that pass, `find` a row (an empty array when none does). Taking out a row, `for...of` and `push` are under "Rows of a 2-D array" below.
  ```typescript
  const rows = lines.map(s => s.split("\t"));       // map that gives arrays: a 2-D array
  const errors = rows.filter(r => r[1] == "Error");  // a row at a time
  const names = rows.map(r => r[0]);                  // a 1-D array
  ```
  * **`map` that gives arrays:** a `map` whose callback returns an array a row gives a 2-D array. It has as many columns as the longest row; the rest of the short rows is the type's default value (`""`, `0` and so on). When every row is empty, the result is an empty array. A callback that returns a 2-D array is an error (`E0370`).
  * **Transpilation specification:** in the loop, each row is copied into a 1-D temporary array before the callback gets it. When the result is a 2-D array, the rows are first gathered in a `Variant` array, then copied after `ReDim m(0 To rows - 1, 0 To columns - 1)` with the length of the longest row. A 2-D array literal (`[[1, 2], [3, 4]]`) becomes `ReDim` and an assignment to each cell (when its rows are not literals, the rows are gathered and copied as above).
* **Rows of a 2-D array:** a 2-D array is a table of a set number of rows and columns (a VBA 2-D array): every row has the same length (the number of columns).
  ```typescript
  const rows: string[][] = [];
  for (const line of lines) {
      rows.push(line.split("\t"));     // adds a row
  }
  const head = rows[0];                // a copy of the row (string[])
  for (const r of rows) { }            // a copy of each row
  rows[1][2] = "done";                 // elements can be written
  ```
  * **`m[i]` (a row):** returns a copy of row `i` (`T[]`, as long as the number of columns). `m[^1]` is the last row. A row outside the array is run-time error 9. Being a copy, it cannot be assigned to (`m[i] = r`) or be the object of a method that changes it such as `push` (`E0321`). Elements are read and written with `m[i][j]` (no copy is made).
  * **`for...of`:** puts a copy of each row in the loop variable.
  * **`m.push(row)`:** adds `row` after the last row. A `row` longer than the number of columns adds columns to the array (the other rows have the type's default value there); a shorter one leaves the rest of its columns at the default value (as a `map` that gives arrays does). When there would still be no column (an empty row added to an empty array), nothing is added.
  * **Transpilation specification:** taking out a row and `for...of` check that the row is in range (`Err.Raise 9` if not) and copy its elements into a 1-D temporary array (into the loop variable for `for...of`). As VBA's `ReDim Preserve` can only change the last dimension (the columns), `push` copies the array into a new one of one more row and assigns it (`ReDim t(0 To rows, 0 To columns - 1)`, a double `For` copy, `m = t`, then an assignment to each cell of the new row). A local 2-D array that a loop pushes to has its capacity (in rows) doubled, as a 1-D array does, to copy it fewer times, and is cut to its length after the loop (§13.3). An array the loop reads with `m[^k]` gets no extra capacity (its end would be the end of the capacity; the same holds for 1-D arrays).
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

### 4.6 VBA arrays held in `any` (multiple indexes, `redim` / `redimPreserve` / `erase`)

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
* **`redim` of a typed array (`int[]` and the like):** VBA's `Dim a() As Long` / `ReDim a(1 To n)`. An array of one dimension has those bounds, and its new elements are the initial value of the element type (`0`, `""`, …). `length` and `for...of` count from 0; the bounds are read with `lBound` / `uBound`. The debug run does the same (a copy made by an assignment has the same bounds).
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
14. ** Spelling of host names:** writing Excel / VBA / Office members and globals in the VBA spelling (`ws.Cells`, `MsgBox`) gives a warning (`W0304`). The meaning does not change, and `ras check --fix` and the quick fix rewrite them to camelCase (§15.3.1).
15. ** `typeof` comparison:** comparing with a JavaScript type name, as in `typeof x == "string"`, gives a warning (`W0312`). `typeof` returns the same name as VBA's `TypeName` (§2.6.4).
16. **(Added) Use of a cell value (`cellValue`):** using a `cellValue` value, which may be an error value (such as `#N/A`), in a comparison, an operation, a condition, a type conversion, or an assignment to something other than `cellValue` without narrowing it with `isError()` or the like gives a warning (`W0313`). This is because VBA raises run-time error 13 (type mismatch) only when the value is an error value (§2.6.6).

---

## 7. Toolchain architecture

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
* **Parser:** a hand-written recursive descent parser (emphasizing error recovery and, for the LSP, position information and subtree reuse).
* **Libraries adopted and reference implementations:** see §17.
* **Platforms:** distribution targets Windows (x64 / arm64). Live sync (§14.1 to 14.8) is Windows-only. Build, check, LSP and offline writing (§14.9) depend on neither Excel nor Win32, so they also run on Linux for CI.

### 7.3 CLI

| Command | Description |
|---|---|
| `ras init` | Generates `ras.toml` and a scaffold. For the empty workbook of `--workbook`, the font of the "Normal" style is chosen, as Excel does for a new workbook, according to the PC's display language (for Japanese, Yu Gothic 11) |
| `ras project rename <name>` | Renames the project: `project.name` in `ras.toml` (the letters, digits and `_` of the name), the file name of the workbook in the project's folder (`<name>.xlsm`, keeping its extension) and `project.workbook`, and the name of the project's folder (`--keep-folder` and `--keep-workbook` keep those; `--dry-run` only shows what would change). When the workbook is open in Excel, or a file or folder of the new name exists, nothing is changed and it is an error. The places in the sources that name the workbook by its old file name (`workbooks("Old.xlsm")`) are not changed but are shown in a warning |
| `ras check [--fix]` | Type check and lint only. `--fix` writes warnings that can be fixed mechanically (§6 rule 14) back to the source and then checks |
| `ras build [--release]` | Outputs the VBA files to `build/`. `--release` defaults the optimization level to `-O2` |
| `ras watch` | Incremental build plus live sync while watching for changes |
| `ras sync [--pull]` | Syncs with Excel once (`--pull` is the Excel → local direction: takes the workbook file into `vba/`, §14.7.5) |
| `ras pack [<book>]` | Rewrites the VBA project inside the workbook file directly, without starting Excel (§14.9). `--via-excel` switches to writing through an invisible Excel (§14.9.5) |
| `ras unpack [<book>]` | Extracts the VBA source from the workbook file into `vba/`, without starting Excel (§14.9) |
| `ras lsp --stdio` | Starts as an LSP server (called from the VS Code extension) |
| `ras setup [--check] [--yes] [--disable]` | The "Trust access to the VBA project object model" setting (sets the registry value `AccessVBOM` with the user's consent) and installation of RASBridge (the current version uses no RASBridge, so only the setting; §14.9.6) |
| `ras typegen <TypeLib>` | Generates RAS type definitions (`.d.ras`) from a COM type library |
| `ras fmt` | Formatter |
| `ras test [<file>...]` | Runs the tests in `test/` (§14.12). By default it runs on the Excel stand-in without using Excel, and `--excel` runs against the real Excel. `--reporter json` outputs the results as JSON |
| `ras run [<Module.proc>]` | Runs a function without Excel and shows the output, errors and changed cells (§14.13). `--json` outputs the result as JSON |
| `ras book dump [<book>]` / `ras book diff <before> <after>` / `ras book grep <text> [<book>]` / `ras book view [<book>]` / `ras book samples <recipe>` / `ras book new <book>` | Outputs the contents of a workbook as text, compares two workbooks, finds in every sheet, and shows it as a grid (§14.14) |
| `ras sheet add` / `copy` / `remove` / `rename` / `list` | Adds, copies, deletes and renames sheets, changing the workbook and the files in `objects/` together (§14.16) |
| `ras excel run <Module.proc> [args…]` / `ras excel compile` / `ras excel compare` | Writes the project into a copy of the workbook and runs a function, or compiles the VBA, in an Excel started for it; reads and answers the dialogs and shows where errors are in the `.ras` sources (Windows only, §14.17) |
| `ras explain [<code>]` / `ras cheatsheet` | Shows the explanation of an error or warning code (§14.15) and the syntax cheat sheet |
| `ras doc <name>` | Shows the API of the type definitions (signature, description, VBA name, whether the stand-in has it) (§14.15) |

### 7.4 Responsibilities of the VS Code extension (minimal)

* It only launches the binary given by the `ras.path` setting (searched for on PATH when unset) and connects to it as an LSP client.
* All commands are delegated to the LSP's `workspace/executeCommand`: "Show generated VBA", "Sync with workbook", "Add sheet", "Copy sheet", "Delete sheet", "Rename sheet" (§14.16), "Open in Excel", "Run macro", "Run form in Excel".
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

## 8. Optimization: inline expansion and automatic expansion in loops

Function calls carry a large overhead in VBA (especially when arguments are `Variant` or the call crosses modules). RAS reduces calls with the following two mechanisms.

### 8.1 The `inline` keyword (explicit inlining)

```typescript
inline function clamp(v: double, lo: double, hi: double): double {
    return v < lo ? lo : (v > hi ? hi : v);
}
```

* Every call to an `inline` function is expanded into the caller. It is always expanded regardless of the optimization level (except at `-O0`, where debuggability takes priority and a normal call is made). Once the calling procedure nears VBA's 64KB limit, though, the calls after that are not expanded (§8.2).
* For `export inline function`, a normal function definition is also emitted so that it can be called from other modules and from the macro list. A non-exported inline function does not have its definition emitted at all (all calls are already expanded).
* Direct or indirect recursion is a compile error.
* `noinline function` suppresses automatic expansion (§8.2).

### 8.2 Automatic expansion in loops

At `-O1` and above, calls inside a loop body (including nested loops) that satisfy all of the following are expanded automatically.

* The callee is a RAS function in the same project and its source is available
* It is not recursive and not `noinline`
* The cost of its body (number of HIR nodes) is at or below the threshold (`-O1`: 40, `-O2`: 120; configurable in `ras.toml`)
* The callee contains no `On Error Resume Next`-style try, no `Static`-equivalent state, and no `using` (if it did, the error state of the expanded code would leak into the caller)
* The callee does not reference a `Private` module variable or function of another module (it would not be visible from the expansion site)
* The expansion does not bring the calling procedure close to VBA's 64KB limit (§13.8: once the expansions in one procedure are over 24,000 bytes or 3,000 statements, the calls after that are not expanded, and a Hint is shown. The same holds for `inline` functions; a non-exported `inline` function has its definition emitted when a call to it was not expanded)

Calls outside loops are expanded only at `-O2` and only when the body is very small (cost 10 or less).

### 8.3 Semantics of expansion (guarantees)

After expansion, the evaluation order, side effects, and by-value / by-reference semantics of the source are preserved exactly.

* **By-value arguments:** The actual argument is evaluated exactly once and assigned to a temporary variable. However, if the actual argument is a "simple variable or literal without side effects" and the formal parameter is not reassigned in the body, it is substituted directly and the temporary variable is omitted.
* **`byref` arguments:** Substituted with the actual argument's lvalue. If the lvalue's subscripts contain expressions (such as `a(f(i))`), the subscripts are first evaluated into temporary variables and fixed.
* **Local variables:** Renamed to `ras_inl{N}_{name}`, their declarations are hoisted to the top of the calling procedure, and they are explicitly initialized at the expansion site (§13.1).
* **Early `return`:** A `return` that is not at the end of the body is converted into an assignment to the result variable plus a `GoTo` to a label `RAS_InlEnd_{N}` that is unique per expansion.
* **Calls within expressions:** When a call to be expanded appears inside an expression, the compiler converts that statement to A-normal form (ANF) and expands it into a sequence of statements while preserving the evaluation timing of short-circuit evaluation (`&&`, `||`), the ternary operator, and loop conditions. A call inside a loop condition is converted to the form `Do ... If Not cond Then Exit Do ... Loop`.

### 8.4 Code conversion example

**RAS code:**
```typescript
for (let i = 0; i < n; i++) {
    total += clamp(values[i], 0, 100);
}
```

**Output VBA code:**
```vba
    For i = 0 To n - 1
        ' @inline clamp (util.ras:1)
        If values(i) < 0 Then
            ras_inl1_ret = 0
        ElseIf values(i) > 100 Then
            ras_inl1_ret = 100
        Else
            ras_inl1_ret = values(i)
        End If
        total = total + ras_inl1_ret
    Next i
```

### 8.5 Other loop optimizations

* **Converting `for` to `For...Next`:** `for (let i = a; i < b; i++)` is converted to `For i = a To b - 1` when `i` and `b` are not modified in the body and the step is constant (VBA's `For` evaluates the upper bound only once, so the compiler verifies the conditions under which this matches JS's per-iteration evaluation). When the conditions are not met, it is converted to `Do While`.
* **Loop-invariant hoisting:** `arr.length`, `obj.count`, and property chains on the same object (such as `ws.range("A1").font`) that can be determined to be invariant inside the loop are saved to temporary variables before the loop. A COM object's properties are considered invariant only when there is no write, method call, or unknown function call on that object inside the loop.
* **`With` blocks:** Consecutive member accesses on the same object expression are converted to `With`.
* **String concatenation:** `s += ...` inside a loop is automatically converted to the runtime's string buffer (a scheme that reserves space with `Space$` and writes into it with `Mid$`) (`-O2`).
* **Functions with `$`:** `Left`, `Mid`, `Trim`, etc. are emitted as the `$` versions that return a `String` type (`Left$`, etc.).

---

## 9. Automatic bulk conversion between Range and 2D arrays

Reading and writing cells one by one costs one COM call each time and is extremely slow. RAS detects cell-access patterns in loops and automatically converts them to **bulk transfers between a Range and a 2D array**.

### 9.1 Writing (loop → array → bulk assignment to Range)

**RAS code:**
```typescript
const ws = Sheet1;
for (let r = 2; r <= last; r++) {
    for (let c = 1; c <= 5; c++) {
        ws.cells(r, c).value = r * c;
    }
}
```

**Output VBA code:**
```vba
    If last >= 2 Then
        ReDim ras_buf1(0 To last - 2, 0 To 4)
        For r = 2 To last
            For c = 1 To 5
                ras_buf1(r - 2, c - 1) = r * c
            Next c
        Next r
        ws.Range(ws.Cells(2, 1), ws.Cells(last, 5)).Value = ras_buf1
    End If
```

### 9.2 Reading (bulk fetch of a Range → array reference)

**RAS code:**
```typescript
let sum = 0;
for (let r = 2; r <= last; r++) {
    sum += ws.cells(r, 1).value;
}
```

**Output VBA code:**
```vba
    If last >= 2 Then
        ras_src1 = RAS_Read2D(ws.Range(ws.Cells(2, 1), ws.Cells(last, 1)))
        For r = 2 To last
            sum = sum + ras_src1(r - 2, 0)
        Next r
    End If
```

`RAS_Read2D` absorbs the VBA trap that "`.Value` of a single-cell Range returns a scalar, not an array", and always returns a **0-based** 2D array.

### 9.2.1 Subscript rules (0-based)

* All RAS arrays are 0-based (§13.3), and 2D arrays derived from a Range are no exception. For both the automatic conversion (§9.1, §9.2) and the explicit API (§9.4), the subscripts visible to RAS code are 0-based `[row - first row][column - first column]`.
* **Zero-copy rebasing:** The array returned by `Range.Value` is 1-based. Copying the elements again would carry a non-negligible cost for large ranges, so `RAS_Read2D` does not copy the array body; it directly rewrites the `SAFEARRAY` descriptor's `rgsabound[].lLbound` to 0 (using `RtlMoveMemory`. Obtaining the `SAFEARRAY*` inside a `Variant` and the 32-bit / 64-bit difference in offsets within the descriptor are emitted for both, following the rules in §11).
  * The rewrite is done only when `cLocks = 0`, `cDims = 2`, and neither `FADF_STATIC` nor `FADF_FIXEDSIZE` is set in `fFeatures`. When the conditions are not met, it falls back to copying the elements.
  * In the write direction no conversion is needed, because assigning to `Range.Value` accepts a lower-bound-0 array as is.
* **Single row / single column:** A one-column Range is also treated as a 2D array (`n × 1`). When you want a 1D array, use `range.toColumn()` / `range.toRow()` (these involve a copy).

### 9.3 Conditions for applying the conversion

The compiler converts automatically only when all of the following are satisfied (otherwise it does not convert and shows the reason as a Hint).

1. **The target sheet expression is invariant within the loop** (a `const` variable, a code name, or an object fixed outside the loop).
2. **The subscripts are linear expressions of the induction variable** (the forms `r + k`, `c - k`, where `k` is loop-invariant), and the rectangular region is statically determined from the loop range (before the loop starts).
3. **The property accessed is one of `value` / `value2` / `formula` / `formulaR1C1`**, and the same property is used before and after the conversion (`.Value` is never silently changed to `.Value2`, because dates and currency values would change).
4. **There are no other operations on the same sheet inside the loop:** no formatting changes, `Select`, row/column insertion or deletion, other cell accesses, or unknown function calls that might touch the sheet (calls that could not be expanded, `Application.Run`, COM method calls).
5. **For writes, every cell in the rectangle is written unconditionally** (no conditional writes, `continue`, or `break`). Bulk-writing partial writes would overwrite the formulas of the cells that are not written with values.
6. **The written region is not read back in the same loop** (reading back is allowed only when it can be replaced by an array reference).
7. **There is no early exit by `break` / `return` / exception** (for writes; reads may exit early).

### 9.4 Explicit control

* Attaching `@bulk` to a loop converts it while ignoring, at the user's responsibility, some of conditions 4–6 (those that the side-effect analysis conservatively judged unacceptable). If condition 5 is not met, use the approach of first reading the existing contents with `.Formula` and then writing them back.
* `@nobulk` suppresses the conversion.
* Explicit APIs are also provided:
  * `range.toArray(): any[][]` — always a 0-based 2D array (§9.2.1)
  * `range.fromArray(arr)` — resizes the Range to the array size and assigns in bulk (the array's lower bound does not matter)
  * `sheet.usedTable(): any[][]` — fetches the used range in bulk

#### 9.4.1 A range extended up, down, left, and right (`extend`)

`range.extend(up?: int, down?: int, left?: int, right?: int): Excel.Range` returns a range with `up` rows added above, `down` rows below, `left` columns to the left, and `right` columns to the right (saving the trouble of combining `Offset` and `Resize`).

```typescript
const r = Sheet1.range("B3:C3");
r.extend(1, 1, 1, 1);          // A2:D4
r.extend(down: 2);             // B3:C5 (named argument; §3.3)
r.extend(left: 1, right: 2);   // A3:E3
r.extend(undefined, 1);        // B3:C4 (undefined leaves that side unspecified)
Sheet1.range("A1:D4").extend(-1, -1, -1, -1);   // B2:C3 (negative numbers shrink)
```

* **Arguments:** All can be omitted, and an omitted side is 0 (not extended). Each takes an `int` and can be passed either by named argument (`up` / `down` / `left` / `right`) or by position. A nonexistent argument name is `E0412`, and 5 or more arguments is `E0402`.
* **The original range:** Not changed (a new `Range` is returned). The number of rows and columns is counted on the first area (same as `Resize`).
* **Out of bounds:** If the result goes past the edge of the sheet or the number of rows or columns becomes 0 or less, it is run-time error 1004 (same as Excel's `Offset` / `Resize`). It is not clipped at the edge.
* **Transpilation:** Calls the runtime's `RAS_RangeExtend(rng, up, down, left, right)` (`rng.Offset(-up, -left).Resize(rng.Rows.Count + up + down, rng.Columns.Count + left + right)`). The range expression is evaluated only once.
* **Editor:** Completion, hover, and parameter info show the signature and a description of each argument, and the named-argument names (such as `up:`) are completed.

#### 9.4.2 A range specified by row and column numbers (`ws.range(top, left, bottom, right)`)

The `range` of `Excel.Worksheet` can also be called with four row/column numbers. `ws.range(top, left, bottom, right)` returns the range from the cell (`top`, `left`) to the cell (`bottom`, `right`).

```typescript
Sheet1.range(2, 4, 8, 9);              // D2:I8
Sheet1.range(1, 1, last, 0cE);         // A1:E{last} (can be combined with column-number literals, §2.2)
```

* **Arguments:** All four are `int` (none can be omitted). Calls with 1 or 2 arguments work as before (`range("A1")`, `range("A1", "B2")`), and 3 arguments is an error (`E0402`).
* **Out of bounds:** A number of 0 or less, or beyond the number of rows or columns of the sheet, is run-time error 1004 (same as `Cells`). Even if top/bottom or left/right are reversed, the result is the range containing the two cells (same as `Range(Cell1, Cell2)`).
* **Transpilation:** Emits `ws.Range(ws.Cells(top, left), ws.Cells(bottom, right))`. The sheet expression is evaluated only once (if it is not a variable or code name, it is put in a temporary variable).
* **Editor:** Hover and completion details show `range(top: int, left: int, bottom: int, right: int): Excel.Range` as the other way to call it (parameter info is in §16.2).


#### 9.4.3 The bottom-right cell of a range (`lastCell`)

`range.lastCell: Excel.Range` is a read-only property that returns the bottom-right cell of a range (the cell in the last row and last column).

```typescript
const last = Sheet1.usedRange.lastCell;           // bottom-right cell of the used range
const lastRow = Sheet1.usedRange.lastCell.row;    // last used row
Sheet1.range("B3:D9").lastCell;                   // D9
```

* **Multiple areas:** The bottom-right cell of the first area (counted on the first area, like `Rows.Count` / `Columns.Count`). For a single cell, the cell itself.
* **Misuse:** Calling it with `()` (`lastCell()`) is `E0382`, and assigning to it is `E0325`. Properties of the returned cell can be assigned to (`lastCell.value = 1`).
* **Transpilation:** Calls the runtime's `RAS_LastCell(rng)` (`rng.Cells(rng.Rows.Count, rng.Columns.Count)`). The range expression is evaluated only once.
* **Editor:** Shown as a property in completion and hover.

### 9.5 Extension methods for Range, sheet, and workbook (RAS standard library)

Frequently written Excel macro tasks — finding a table's headings, following merged cells as a single cell, counting the last row, and reading and writing a table by selecting columns by heading — are provided as extension methods of the RAS standard library (§3.2.4; usable without an import). Names and arguments match the APIs of xljs (`cool0707/xljs`) that do the same thing (`sheet.find` / `findAll`, `lastRow`, `pick` / `untilBlank` of `toRowObjects`, `book.sheet`, `book.copySheet`).

| Member | Description |
|---|---|
| `ws.find(what, match?, strict?, visibleOnly?, order?): Excel.Range` | The first matching cell in the sheet (`null` if none) |
| `ws.findAll(…)` / `range.findAll(…): Excel.Range[]` | All matching cells |
| `ws.findByHeaders(column, row, strict?, visibleOnly?)` / `range.findByHeaders(…)` | The cell where a column heading and a row heading intersect |
| `range.stepOffset(rows?, columns?, visibleOnly = true)` | The cell moved to, counting a merged cell as one and skipping hidden rows and columns |
| `range.stepResize(rows = 1, columns = 1, visibleOnly = true, withinBorders = false)` | The range extended with the same way of counting |
| `ws.lastRow(skipBlank?)` / `ws.lastColumn(skipBlank?)`, `range.lastRow(…)` / `range.lastColumn(…)`: `int` | The number of the last row / column with a value or formula (0 if none) |
| `cell.readTable(pick?, untilBlank?): cellValue[][]` | The table data starting from the top-left cell of the heading row |
| `cell.writeTable(values, pick?)` | Writes below the table's headings |
| `book.sheet(name)` / `book.copySheet(sheet, name?, before?, after?)` | Returns a sheet by name or regular expression / copies a sheet |
| `workbooks.opened(path)` / `workbooks.ensureOpen(path, readOnly?, updateLinks?)` | The open workbook / opens it if it is not open |

#### 9.5.1 Finding (`find` / `findAll` / `findByHeaders`)

```typescript
const name = Sheet1.find("氏名");                          // also matches "氏　名" (with a full-width space)
const total = Sheet1.find(/^Total/);                        // regular expression
const codes = Sheet1.columns(1).findAll(/^A-\d+$/, visibleOnly: true);
const april = Sheet1.findByHeaders("Apr", "Sales");         // the cell where the column heading "Apr" and the row heading "Sales" intersect
```

* **Cells searched:** Cells that have a value (for a sheet, its used range; for a range, the used range within it). A merged cell is found only once, as its top-left cell (because the cells other than the top-left one have empty values). Cells with error values are not found. A range made of multiple areas is searched in area order.
* **`what`:** A string is compared with the cell's text (for a number or date cell, both the value converted to text (`"1200"`) and the displayed text (`"1,200"`)). A regular expression (`VBScript.RegExp`, §2.8) is applied to the cell's text. A number or date is compared by value (`CDbl`), and a boolean with the value of a boolean cell.
* **`match`:** `"whole"` (default; the whole cell) or `"partial"` (part of the cell). Any other string is an exception.
* **`strict`:** With `false` (default), strings are compared after converting full-width to half-width, upper case to lower case, and removing whitespace (full-width spaces, tabs, line breaks) (`StrConv(…, vbNarrow)`; katakana also becomes half-width). A regular expression is applied to the original text, and if it does not match, also to the text with full-width converted to half-width. With `true`, they are compared as is.
* **`visibleOnly`:** If `true`, cells whose row or column is hidden (including rows hidden by a filter) are excluded. The default is `false`.
* **`order`:** `"rows"` (default; row by row, from the left) or `"columns"` (column by column, from the top).
* **`findByHeaders(column, row)`:** In the range (sheet), searches for the heading `column` in row-by-row order and the heading `row` in column-by-column order, and returns the cell where the column of `column` and the row of `row` intersect. `null` if either is missing.
* **`find` on a Range:** Because Excel has `Range.Find`, searching within a range is done with `findAll` (the first one is `findAll(…)[0]`, or Excel's `find`).

#### 9.5.2 Following cells (`stepOffset` / `stepResize`)

```typescript
const value = Sheet1.find("Name").stepOffset(0, 1).value;   // right of the heading (one to the right even for a merged input field)
const body = Sheet1.find("Details").stepOffset(1, 0).stepResize(5, 3);
const box = Sheet1.range("B2").stepResize(10, 10, withinBorders: true);   // only inside the border frame
```

* **How it counts:** A merged cell is counted as one cell (if `A1:B1` is merged, one column to the right of A1 is C1), and if the cell reached is a merged cell, its top-left cell is returned. Passing through a merged cell keeps the column (row) moved along (down from column B through merged `A2:B2` to B3, not to column A of the merged cell's top-left; one row down from G1 of `F1:G1` is G2). With `visibleOnly` (default `true`), hidden rows and columns are skipped without being counted. Unlike `Offset` / `Resize`, this lets you move as things look on screen even in forms with merged cells and hidden rows and columns.
* **`stepOffset(rows, columns)`:** Moves one step at a time, columns first and then rows. If the range has multiple cells, the result is the range combining each moved cell (`Union`). Going outside the sheet is run-time error 1004.
* **`stepResize(rows, columns)`:** The range combining the cells reached by moving `columns` cells to the right and `rows` cells down from the range's top-left cell (or the top-left of it, if merged). Skipped rows and columns are not included (the result becomes multiple areas). With `withinBorders`, it extends only while the border frame continues: for cells to the right, while the top and bottom borders are the same as the first cell's and the left border is the same as the first cell's right border; for rows below, while the top border is the same as the first cell's bottom border and the left-edge and right-edge borders are the same as the first row's (color, line style, and weight are compared).

#### 9.5.3 Last row and last column (`lastRow` / `lastColumn`)

```typescript
const last = Sheet1.lastRow();                          // last row with a value or formula in the sheet
const lastA = Sheet1.columns(1).lastRow();              // last row of column A
const lastHead = Sheet1.rows(1).lastColumn();           // last column of row 1
const filled = Sheet1.columns(3).lastRow(skipBlank: true);   // do not count formulas that result in ""
```

* **Cells counted:** Cells that have a value or formula (`Find("*", LookIn:=xlFormulas, SearchDirection:=xlPrevious)`; formulas that result in `""` are also counted). Unlike `End(xlUp)`, hidden rows and rows hidden by a filter are also counted, and a column with nothing returns 0 (not 1). A merged cell with a value is counted up to the last row (column) of the merge. Cells with formatting only are not counted.
* **`skipBlank`:** Does not count cells whose value is empty or only whitespace (including full-width spaces) (including formulas that result in `""`).
* **Range:** Counted within the used range inside the range. A sheet's `lastRow()` is `usedRange.lastRow()`.

#### 9.5.4 Reading and writing a table (`readTable` / `writeTable`)

```typescript
// From the top-left cell of the heading row, read the table's columns selected by heading (a 2D array; the heading row is not included)
const rows = Sheet1.find("Code").readTable(["Code", /Amount|Sales/, null, 3], untilBlank: true);
// Below the headings, write columns selected by heading (other columns are left as they are)
Sheet2.range("A1").writeTable(rows, ["Code", "Amount"]);
```

* **The table:** The heading row runs from this cell (the top-left cell, for a range) to the right, up to just before the first empty cell. The data runs from the row below the headings to the last row (`lastRow`) of the table's columns. If there is no table, an array with 0 rows.
* **`pick`:** The columns to read (write) and their order. A heading string (like `find` with `strict: false`, it ignores differences between full-width and half-width, upper and lower case, and whitespace), a regular expression, a position from the left edge of the table (`int`; from 0), or `null` (an empty column when reading, skipped when writing). A heading that is not found is an exception (the message lists the table's headings). If omitted, all the table's columns.
* **`untilBlank`:** Treats a row in which all the table's columns are empty as the end of the table, and does not read what is below it (totals, notes).
* **`writeTable(values, pick)`:** Writes column `j` of `values` to the column `pick[j]`, starting immediately below the heading (one write per column). If `pick` is omitted, `values` is written as is from the left edge of the table (`fromArray`). `values` is a typed 2D array (`T[][]`).

#### 9.5.5 Sheets and workbooks (`sheet` / `copySheet` / `opened` / `ensureOpen`)

```typescript
const ws = thisWorkbook.sheet(/^\d{4}-\d{2}$/);        // the first worksheet whose name matches (null if none)
const next = thisWorkbook.copySheet(Sheet1, "May");     // copy right after the source sheet and give it a name
const src = workbooks.ensureOpen(path, readOnly: true); // the workbook if open, otherwise open it
const book = workbooks.opened("sales.xlsx");            // null if not open
```

* **`book.sheet(name)`:** A string is the worksheet with the same name. If there is none, compares ignoring differences between full-width and half-width, upper and lower case, and whitespace, and if exactly one matches, that sheet. A regular expression is applied to the name (and to the name converted from full-width to half-width), and the first matching sheet is returned. `null` if none. Chart sheets are not targeted.
* **`book.copySheet(sheet, name, before, after)`:** Copies with `Worksheet.Copy` and returns the copied sheet (not `ActiveSheet`, but the sheet at the position where it was placed). If `before` / `after` are omitted, the copy goes right after the source sheet for the same workbook, or at the end for another workbook. When `name` cannot be set (a sheet with the same name exists, or it contains unusable characters), the copied sheet is deleted without confirmation and that error is thrown.
* **`workbooks.opened(path)`:** Among the open workbooks, the one whose name (`Workbook.Name`) is the same as the last part of `path` (case-insensitive). Because Excel cannot open two workbooks with the same name, it is determined by name.
* **`workbooks.ensureOpen(path, readOnly, updateLinks)`:** Returns `opened(path)` if there is one, otherwise the workbook opened with `workbooks.open(path, updateLinks:, readOnly:)` (an exception if `path` is empty).

---

## 10. Controlling application state (one-line API)

A runtime API is provided that stops and resumes screen updating, events, automatic calculation, and so on in one line.

### 10.1 API list

| RAS | Description |
|---|---|
| `using _ = fastMode();` | Stops screen updating, events, automatic calculation, alert display, and status bar display, and restores the original state when leaving the scope (even on error) |
| `using _ = fastMode({ calc: false });` | Individual items can be excluded (`screen`, `events`, `calc`, `alerts`, `statusBar`, `cursor`). `interactive: false` additionally blocks user input (by default it is not blocked; §10.4.5) |
| `@fast export function f() {...}` | A decorator that applies `fastMode()` to the whole function |
| `suspendScreen()` / `resumeScreen()` | `ScreenUpdating` |
| `suspendEvents()` / `resumeEvents()` | `EnableEvents` |
| `suspendCalc()` / `resumeCalc()` | `Calculation` (`xlCalculationManual` ⇔ the original value) |
| `suspendAlerts()` / `resumeAlerts()` | `DisplayAlerts` |
| `suspendAll()` / `resumeAll()` | All of the above |
| `status("Processing 50%")` | Shows text in the `StatusBar` (reset to `False` when `fastMode` ends) |

### 10.2 Runtime behavior

* **Nesting support:** A depth counter is kept for each item. The original state is saved and the item is stopped only when the depth goes 0→1, and the saved state is restored only when it goes 1→0. Even if a function that uses `fastMode` calls another function that uses `fastMode`, screen updating is not resumed when the inner one ends.
* **Saves and restores the original state:** It does not always restore to `True` / `xlCalculationAutomatic`; it restores to the value before stopping.
* **Avoiding the calculation-mode trap:** Setting `Application.Calculation` while no workbook is open causes an error, so the runtime guards against it.
* **Guaranteed restoration on error:** `using` always restores via `finally`. In addition, the top-level handler at the macro entry (§12.3) resets all counters to 0 and restores the state, so an uncaught error cannot leave `EnableEvents = False` behind.

### 10.3 Code conversion example

**RAS code:**
```typescript
@fast
export function rebuildReport() {
    // ...
}
```

**Output VBA code:**
```vba
Public Sub rebuildReport()
    RAS_EnsureInit
    On Error GoTo RAS_Handler
    RAS_SuspendAll
    ' ... body ...
RAS_Finally_0:
    RAS_ResumeAll
    Exit Sub
RAS_Handler:
    RAS_ResetAppState
    RAS_ReportError "Report.rebuildReport", Err
End Sub
```

---

### 10.4 Automatic insertion of `DoEvents`

To keep Excel from showing "Not Responding" during long loops and to let the user interrupt with the Esc key, the compiler **automatically inserts `DoEvents`, thinned out, at places where things are likely to stall**. Users do not need to write `DoEvents`.

#### 10.4.1 Insertion points

It is inserted at the end of a loop (just before returning to the next iteration). The target is a loop that falls under any of the following.

* `while` / `do-while` / an infinite loop (`for (;;)`)
* A `for` / `for-of` whose iteration count is not determined until run time
* A `for` whose iteration count is known at compile time and is at or above the threshold (default 10,000)
* A loop whose body contains a COM call, file I/O, or a call to a function that contains a loop

Handling of nested loops:

* In principle it goes in the innermost target loop.
* However, if the innermost loop's iteration count is a small constant (such as `for (let c = 0; c < 5; c++)`), it goes in the next loop out.
* Only one place is used per nest of loops.

Outside loops, the standard library's `sleep(ms)` / `waitUntil(...)` split the wait into short pieces and call `DoEvents` between them.

#### 10.4.2 Thinning out

A single `DoEvents` call is heavy, so it is thinned out in two stages.

1. **Counter check (expanded inside the loop):** A check consisting only of one addition and a bit operation. The call to `RAS_Yield` is limited to once every N iterations.
2. **Time / input check (inside `RAS_Yield`):**
   * `DoEvents` is called only when a certain time (default 100ms) has passed since the previous `DoEvents`, or when `GetInputState()` reports pending input (mouse or keyboard).
   * `RAS_Yield` looks at the time elapsed since the previous call and adjusts N automatically. N is increased or decreased in powers of 2 so that it is called roughly every 10ms.

**Output VBA code (loop side):**
```vba
    Do While ras_cond1
        ' ... body ...
        ras_y1 = ras_y1 + 1&
        If (ras_y1 And ras_yieldMask) = 0& Then RAS_Yield
    Loop
```

**Output VBA code (runtime side, outline):**
```vba
Public Sub RAS_Yield()
    Dim now_ As Double
    now_ = RAS_TickMs()                ' GetTickCount value corrected for its 49.7-day wraparound
    RAS_AdjustYieldMask now_           ' raise or lower ras_yieldMask by the interval since the previous call
    If GetInputState() <> 0 Or now_ - ras_lastYield >= RAS_YIELD_MS Then
        ras_lastYield = now_
        DoEvents
    End If
End Sub
```

* `GetTickCount` returns a `Long`, so subtracting directly would overflow (error 6) at wraparound. The runtime converts it to `double` and corrects for the wraparound.
* The `Declare`s of `GetInputState` / `GetTickCount` are emitted for both 32-bit / 64-bit following the rules in §11.

#### 10.4.3 Where it is not inserted

* **Worksheet functions (UDFs, `@udf`) and functions that can be called from them:** Calling `DoEvents` during cell calculation causes recalculation inconsistencies or abnormal termination. This is determined with the call graph.
* **Event handlers (`@on`) and functions that can be called from them:** To prevent reentry during event processing. It is inserted if `@doevents` is attached.
* **`@init`, and a class's `Class_Terminate`**
* **Loops converted to the bulk transfer of §9:** After conversion they consist only of array operations and are often fast enough. If the iteration count is at or above the threshold, it is inserted following the rules of §10.4.1.

#### 10.4.4 Explicit control

* `@nodoevents`: Attach to a function or loop to suppress insertion.
* `@doevents`: Attach to a function or loop to force insertion.
* `yieldNow()`: Calls `RAS_Yield` right there.
* The `[doevents]` section of `ras.toml` sets whether it is enabled overall, the interval, and the count threshold (§15.2).
* The LSP shows the inserted places with CodeLens.

#### 10.4.5 Reentry and interruption during `DoEvents`

During `DoEvents`, user operations and events are processed, so the runtime automatically takes the following measures.

* **Preventing macro reentry:** A running flag `RAS_Busy` is kept. If another macro entry (§12.4) is called from a button or the ribbon while running, it is not executed, and "Busy" is shown (処理中です on Japanese projects) in the status bar. Macros marked `@reentrant` are excluded.
* **Events:** If events are stopped by `events` of `fastMode`, no events occur. If they are not stopped, handlers of events that occur during `DoEvents` run as usual. However, reentry into a handler that is itself running is ignored by the reentry prevention of §12.2.
* **Interruption with the Esc key:** `Application.EnableCancelKey = xlErrorHandler` is set at the macro entry. If Esc is pressed during `DoEvents`, it reaches the top-level handler as error 18, which restores the application state, shows "Cancelled by the user" (ユーザーにより中断されました on Japanese projects), and ends. `using` / `finally` also run on interruption. Interruption can be disabled with `@nocancel`.
* **Conflict with cell edit mode:** If the user starts editing a cell during `DoEvents`, later sheet operations may fail. Specifying `fastMode({ interactive: false })` (`Application.Interactive = False`) accepts no user input and only avoids redraw problems and "Not Responding".

## 11. 32-bit / 64-bit support for `declare` (external DLL functions)

### 11.1 Syntax

The TS `declare module` syntax is reused.

```typescript
declare module "user32" {
    function GetForegroundWindow(): ptr;
    @alias("GetWindowTextW")
    function GetWindowText(hWnd: ptr, lpString: wstr, nMaxCount: int): int;
}
declare module "kernel32" {
    function Sleep(dwMilliseconds: int): void;
    function GetTickCount64(): long;  // 64-bit only → §11.3
}
```

### 11.2 Types for declarations

| RAS type | VBA7 side | VBA6 side | Notes |
|---|---|---|---|
| `ptr` | `ByVal x As LongPtr` | `ByVal x As Long` | Handles and pointers |
| `int` | `ByVal x As Long` | same as left | |
| `short` | `ByVal x As Integer` | same as left | |
| `byte` | `ByVal x As Byte` | same as left | |
| `long` | `ByVal x As LongLong` | not available | |
| `float` | `ByVal x As Single` | same as left | |
| `double` | `ByVal x As Double` | same as left | |
| `wstr` | `ByVal x As LongPtr` | `ByVal x As Long` | `StrPtr(s)` is passed automatically on the calling side (for W-version APIs) |
| `astr` | `ByVal x As String` | same as left | ANSI string (for A-version APIs) |
| `byref T` | `ByRef x As T` | same as left | Output arguments and structures |

### 11.3 Output

For every `declare`, the compiler emits both the VBA7 form (PtrSafe, `LongPtr`) and the VBA6 form using conditional compilation.

```vba
#If VBA7 Then
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetWindowText Lib "user32" Alias "GetWindowTextW" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal nMaxCount As Long) As Long
#Else
Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function GetWindowText Lib "user32" Alias "GetWindowTextW" (ByVal hWnd As Long, ByVal lpString As Long, ByVal nMaxCount As Long) As Long
#End If
```

* Declarations that contain `long` are emitted only inside `#If Win64 Then`, and if called in a 32-bit environment they become a run-time error (or the alternative implementation specified with `@fallback`). The linter warns if one is called outside an `if (Platform.is64bit)` guard.
* A `Dim` of a `ptr`-typed variable in user code also emits `LongPtr` / `Long` separately with `#If VBA7` when VBA6 compatibility is enabled.
* `target.vba6 = false` in `ras.toml` omits the VBA6 output (default is `true`).
* For structures (`declare struct`), the compiler takes the alignment difference on 64-bit into account and prepares both computations, at compile time, for things such as `LenB` that depend on the pointer size.
* Frequently used APIs (`Sleep`, `GetTickCount`, `CopyMemory`, etc.) are provided by the standard library as `import { Sleep } from "win32";`, and only the ones used are emitted.

---

## 12. Automatic boilerplate generation

### 12.1 Common to all modules

The following is added to every module automatically. Users do not write it.

* `Attribute VB_Name = "..."` (generated from the file name)
* `Option Explicit`
* `Option Compare Binary` (explicit, so comparison behavior does not depend on the module)
* `Option Private Module` (for modules that have neither `@macro` nor `export`; keeps the macro list clean)
* Attributes such as a class's `VB_PredeclaredId` (generated from decorators such as `@predeclared`)

No standard module is generated from a file that has no meaningful code (a file with only comments, blank lines and `import`s, which generates no functions, variables, constants, types or the like). Such a file is not included in the output of `ras build`, nor in what sync and `ras pack` write to the workbook. A module generated earlier is removed by sync as one that is no longer generated. Files for sheets and `ThisWorkbook` (§12.2) are treated as "modules with no code" when they have no code, because the module itself cannot be deleted (code generated earlier is cleared by sync; §14.6).

#### 12.1.1 Correspondence between files and modules

RAS files and VBA modules correspond one to one, so that you can tell from the name alone which module of the workbook a file's code goes into, and which file the code of a workbook module came from.

| RAS file | VBA module | Notes |
|---|---|---|
| `src/<name>.ras` | Standard module `<name>` | |
| `objects/<sheet code name>.ras` | The module of that worksheet | §12.2. `objects/` corresponds to "Microsoft Excel Objects" in the VBE Project Explorer |
| `objects/ThisWorkbook.ras` | The workbook module (`ThisWorkbook`) | §12.2 |
| `forms/<form name>.ras` | The code module of that user form | §14.11.2 |

* **A file's code is written only to its corresponding module.** Code written in one file is never written into another file's module.
* **A module's code is generated only from its corresponding file.** The whole module is generated from that file; RAS does not manage just part of the code in a workbook. The RAS-managed region of document modules has been abolished (§14.6). The only exception is boilerplate code that the compiler adds (the initialization call added to `ThisWorkbook` (§12.3), and a form's `RAS_FormInit` (§14.11.5)).
* **Module name:** Determined from the file name (without directory and extension). The first character, and the character after each `_` / `-` / `.` / space, is capitalized, and these separators are removed (`report.ras` → `Report`, `mod_util.ras` → `ModUtil`). A name that starts with a digit gets `Mod` prepended, and names are limited to 31 characters. A name that equals a VBA reserved word gets a trailing `_`. A standard module in `src/` also gets a trailing `_` when its name is that of a type of Excel, Office or VBA (`Borders`, `Shapes`, `Collection`, enums included) or a function of VBA (`Format`, `Str`, `Left` and so on) (`Borders.ras` → `Borders_`): otherwise the module name hides that type or function in the whole project, and a generated `Dim b As Borders` or the runtime's `Format$(…)` does not compile ("expected variable or procedure, not module"; checked in Excel 2021). RAS code refers to the module by its own name (`Borders.recolor()`), and `Module.func` for `ras run` / `ras excel run` can be given with it too. If the file declares a class with the same name (`class Equipment` in `Equipment.ras`), the class module takes that name, so the standard module gets a trailing `_` (`Equipment_`). Files in `objects/` keep their names: the file name (without extension) is the sheet's code name as is (`ThisWorkbook`). If a name determined this way collides, ignoring case, with the name of another file, sheet or form, it is an error (`src/Sheet1.ras` is an error because it collides with the sheet whose code name is `Sheet1`; write the sheet's code in `objects/Sheet1.ras`).
* **Modules without a file:** The following modules are generated by the compiler and have no corresponding `.ras` file.
  * A class module (`<class name>.cls`) for each `class` declaration. One file can contain several classes. For generics, one per type argument (§2.4)
  * `RAS_StructMap__…` (§2.5.6), `RAS_Lambda_…` (§4.1), `RAS_On_…` and `RAS_Events` (§12.2.3), `RAS_Runtime` (§7.5)
* **Names of interface members:** A class that `implements` an interface emits `Private Function <interface>_<member>` for each interface member. VBA cannot implement a member whose name contains `_` (in real Excel this gives the compile error "Object module needs to implement '…' for interface '…'"), so it is an error (`E0342`) to `implements` an interface that has a member containing `_`, or a member whose name equals a VBA reserved word and so gets a trailing `_` (`print` → `print_`). A `_` in the interface's own name is fine.
* Sync and `ras pack` convert workbook code that has no place in this correspondence (hand-written standard modules, hand-written code in sheet modules, and so on) into RAS files and import it, keeping the correspondence (§14.7.1).
* **Shared modules:** The files of the folders of `[[shared]]` in `ras.toml` (§15.2.1) are treated as files of `src/` at the place `into` gives them (`../common/str.ras` is `src/str.ras`, standard module `Str`).

#### 12.1.2 Calling by module name (no `import`)

The name of the standard module of a `src/` file (the module name from §12.1.1; `main.ras` → `Main`) is, like a sheet's code name (§12.2), a global name that can be referenced from any file without `import`. `Main.hoge()` resolves the same as when you write `import * as Main from "src/main"`, and the generated VBA is the same (`Main.hoge()`). This is the same notation as qualifying a call to another module's `Public` procedure with the module name in VBA.

```typescript
// src/util.ras
export function bar(): int {
    return Main.hoge() + 1;     // export function hoge in src/main.ras
}

// objects/Sheet1.ras
export function baz() {
    msgBox(Util.bar());         // export function bar in src/util.ras
}
```

* **What can be referenced:** Only what the module `export`s (including variables and constants such as `Main.hits`, enums and classes). Things that are not exported cannot be referenced.
* **Name:** Written with the same spelling as the VBA module name (`main.ras` is `Main`, `mod_util.ras` is `ModUtil`, `util/b.ras` is `B`). RAS is case-sensitive, so you cannot write `main.hoge()`.
* **Precedence:** Names declared or imported in the file take precedence over module names (aliases such as `import * as U from "src/util"` can also be used). A module whose name is the same as an Excel / VBA global refers to the global. When a local variable in a function would be the same as a module name in VBA, which is case-insensitive (`main` and `Main`), the local variable is renamed in the VBA output (`main_2`).
* **Mutual references:** Modules may reference each other (this also holds for mutual references via `import`).
* **Unqualified calls and extension methods:** An unqualified `hoge()` and that module's extension methods (§3.2) are available only when you `import` them. The module name alone does not bring that module's extension methods into scope (so that you can tell which extension methods are called from the file's `import`s).
* The forms in `forms/`, sheet code names, and `thisWorkbook` are global to begin with (§12.2, §14.11). Files in `test/` (§14.12) do not become workbook modules, so they cannot be referenced by module name (test files can reference `src/` modules by module name).

#### 12.1.3 `import` paths

In the `from` of an `import`, from any file, write the path from the project folder (the folder containing `ras.toml`) without the `.ras` extension. The notation does not depend on where the file is, so you do not need to change `import`s when you move a file.

```typescript
import { padLeft } from "src/lib/str";        // src/lib/str.ras
import { setupBook } from "test/helper";      // test/helper.ras (only from test-side files)
import { z } from "validation";               // the RAS standard library has no path
```

* A **path containing `/`** refers to a project file, and a **name without `/`** (`"validation"`, `"win32"`) refers to a module of the RAS standard library. When a pathless name such as `"main"` is the name of a `src/` file, the `E0121` message shows `"src/main"`.
* **Files that can be `import`ed:** Files in `src/` (a file of a `[[shared]]` folder is written with its path at the place `into` gives it; §15.2.1). Test-side files (§14.12) can be `import`ed only from the test side (`E0701`). Sheet and `ThisWorkbook` files (`objects/`) cannot be `import`ed, and form files (`forms/`) can be `import`ed only from tests (`E0124`; both can be used by name from anywhere: `Sheet1.clearInput()`, `frmInput.show()`).
* **Relative paths (deprecated):** A path starting with `./` / `../` is still read as relative to the file and works, but gives warning `W0121`. `ras check --fix` and the editor's quick fix rewrite it to a path from the project folder (`"../src/main"` in `objects/Sheet1.ras` → `"src/main"`). The earlier resolution that treated `objects/` / `forms/` files as if they were in `src/` (`"../main"`) is likewise read through with a warning.
* **`import` that brings in no names:** `import "validation";` (`import {} from "validation"`) brings in no names and so does nothing (a RAS module has no code that runs on `import`; there is nothing equivalent to TypeScript's side-effect `import`). It is treated as a forgotten part and gives warning `W0122`, which shows the forms `import * as validation from "validation"` / `import { … } from "validation"`. For a `src/` module, it shows that the module can be called by module name without `import` (§12.1.2).
* The `import`s written by the editor's completion (§16.2.7), test generation (§14.12.10) and conversion from VBA (§14.7.1) also use this path form.

### 12.2 Sheet and `ThisWorkbook` files (document modules)

The code of worksheet and `ThisWorkbook` modules (document modules) is written in `objects/<sheet code name>.ras` and `objects/ThisWorkbook.ras` (`objects/` is the directory corresponding to "Microsoft Excel Objects" in the VBE Project Explorer, placed directly under the project alongside `src/` and `forms/`). The compiler emits such a file not as a standard module but as **the entire code of that document module**. Document modules cannot be imported as files even in the VBE, so sync (§14.6) and `ras pack` (§14.9) write directly into the code module. This is the same form as a form's code-behind (§14.11.2).

> **Implementation note (current version):** This section, §12.1.1, §12.2.1 to §12.2.3, the handling of document modules in §14.6, §14.7.1 to §14.7.3 and §14.9, and `ras sheet` in §14.16 are implemented. The VBA generated for `on` in §12.2.3 (the listener class, `off()`, the name set in `OnAction`, cancelling by returning `false`), `ras sheet` against a workbook open in Excel (§14.16), and duplicating the file of a sheet duplicated in Excel (§14.7.2) were verified on a real Excel 2021.

```typescript
// objects/Sheet1.ras (module of the sheet with code name Sheet1)
let lastEdited = "";

@on("Worksheet.Change")
function onChange(target: Excel.Range) {
    lastEdited = target.address;
    this.range("D1").value = now();
}

@on("Worksheet.BeforeDoubleClick")
function onDoubleClick(target: Excel.Range, byref cancel: boolean) {
    cancel = true;
}

/** Clears the input area (can be called from other modules as `Sheet1.clearInput()`). */
export function clearInput() {
    this.range("A2:C100").clearContents();
}
```

```typescript
// objects/ThisWorkbook.ras (workbook module)
@on("Workbook.Open")
function setup() { ... }

@on("Workbook.SheetChange")
function onAnySheetChange(sh: object, target: Excel.Range) { ... }
```

* **Target files:** A file directly under `objects/` becomes the module of the worksheet whose code name is the file name (without extension) (case-insensitive). `ThisWorkbook.ras` becomes the workbook module. You cannot create subdirectories in `objects/`.
  * The code name is the name shown in the VBE project (such as `Sheet1`), not the name on the sheet tab. A file for which the workbook of `project.workbook` in `ras.toml` has no worksheet with that code name is an error (`E0610`). When you change a sheet's code name, change the file name too (`ras sheet rename` changes both together; §14.16). While the workbook is open in Excel and sync is connected, the check is made against the sheets of the open workbook instead of the saved file (a sheet just added in Excel is not in the file until saved).
  * In a project that does not specify a workbook, the existence of a file in `objects/` is taken to mean that a sheet with that name exists (no `declare const Sheet1: Excel.Worksheet;` is needed in `types/`).
  * `ThisWorkbook.ras` corresponds to the workbook module even if the workbook's code name has been changed in the VBE.
  * Chart sheets are not supported.
* **`this`:** Inside functions, `this` represents that sheet (in `ThisWorkbook.ras`, the workbook) (VBA's `Me`). Its type is `Excel.Worksheet` (`Excel.Workbook`) plus the `export function`s of that file. Unlike a VBA sheet module, an unqualified `range(...)` / `cells(...)` does not refer to that sheet (a warning, as in other files; §13.4). Write `this.range(...)` for the cells of that sheet.
* **Events:** In a sheet file, a function marked `@on("Worksheet.<event>")`, and in `ThisWorkbook.ras` a function marked `@on("Workbook.<event>")`, receives the event. The compiler generates in that module an event procedure with the same declaration as the VBE's (such as `Private Sub Worksheet_Change(ByVal Target As Range)`) and calls the handler from it.
  * You can write several handlers for the same event (called in declaration order).
  * Event handlers automatically prevent re-entry (events that the handler itself fires while it runs are ignored). Use `@on("...", { reentrant: true })` to turn this off. Errors not caught by the handler are shown in RAS's error dialog.
  * Handler arguments receive the event's arguments in order from the first, and can be omitted. To rewrite a `ByRef` argument such as `Cancel`, declare it as `byref cancel: boolean`. Each argument's type must be one the event's argument can be given to (as with `on`: `Integer` is `short`, `Range` is `Excel.Range`); a `byref` one must be of the event argument's type (or `any`, and `object` for an object). VBA cannot compile a declaration that does not fit (a `ByRef` argument type mismatch, for example), so it is an error (`E0301`).
  * `@on` can be written only in the file of the thing that raises the event. The following are errors (`E0610`): `@on` on a function in a `src/` file, `@on("Workbook.…")` written in a sheet file, and `@on("Worksheet.…")` written in `ThisWorkbook.ras`. The pre-v0.9 `@on("Sheet1.Change")` (the form that writes the code name) is also `E0610`, and the message tells you to move it to `@on("Worksheet.Change")` in `objects/Sheet1.ras`.
  * Other errors are shared with forms: a nonexistent event (`E0611`), too many arguments (`E0612`), an argument of a type that does not fit (`E0301`), and a function name equal to the generated event procedure name (`Worksheet_Change`) (`E0614`).
  * Events of ActiveX controls on a sheet are received with `@on("<control name>.<event>")` (§12.2.1), and events received with `WithEvents` with `@on("<variable name>.<event>")` (§12.2.2).
  * With `@on`, which event is received is decided at compile time. When it must be decided at run time (attaching the same handling to many controls, attaching and detaching depending on conditions), use `on` / `addEventListener` (§12.2.3).
* **Variables:** Top-level `let` / `const` become variables and constants (`Private`) of that module. Their initial values are set at the same point as variables of a standard module. A `const` written with literals and previously declared constants, using integer addition, subtraction and multiplication and string concatenation (`const first = header + 1`), becomes a VBA `Const` and can be used without waiting for initialization (the same as constants in standard modules).
* **Visibility:** An `export function` becomes a `Public` member of that sheet (workbook) and is called from other modules as `Sheet1.clearInput()` / `thisWorkbook.refresh()` (the same as a `Public` procedure in a VBA sheet module). A sheet's code name and `thisWorkbook` are globals that can be referenced from anywhere, so no `import` is needed (a sheet or `ThisWorkbook` file cannot be `import`ed). To use a `src/` module from this file, either qualify it with the module name (`Main.hoge()`; §12.1.2) or `import` it (`import { hoge } from "src/main"`; §12.1.3). A function that is not `export`ed is `Private`.
  * An `export function` that can be called with no arguments, and a function marked `@macro`, become macro entry points just as in standard modules (wrapped as in §12.4). From Excel they are called by the name `Sheet1.clearInput` (for example when assigned to a button).
* **Things that cannot be written (`E0650`):** Things that VBA cannot put in a document module, and things that work only in a standard module, are errors. Put what you want to share in a `src/` standard module and use it via `import`.

  | Cannot be written | Reason |
  |---|---|
  | `export`ed variables and constants (`export let` / `export const`) | VBA cannot put a `Public Const`, or a `Public` array, fixed-length string or struct variable, in an object module. Variables are treated as something that cannot be published wholesale; publish them through functions |
  | `export`ed enums and type aliases, structs (`struct`), classes and interfaces | VBA cannot put a `Public Type` in an object module. Other files cannot `import` this file, so they cannot reference the types |
  | `declare module` (declaring DLL functions) | A `Public Declare` callable from other modules cannot be put in an object module |
  | Top-level statements | `Main` (§12.4) belongs to the standard module |
  | `@udf` | Excel can call from a cell formula only functions in standard modules |
  | `@ribbon` | Ribbon callbacks are not called unless they are in a standard module |
  | `@init`, extension methods | They are used project-wide, so put them in a standard module |

* **Same name as a sheet (workbook) member (`E0651`):** You cannot declare a function or variable with the same name (case-insensitive) as a member the sheet (workbook) has (`name`, `range`, `activate`, `calculate`, etc.; this includes the names of controls on the sheet (§12.2.1)). Otherwise it would be undecided which one `Sheet1.name` or `this.name` refers to.
* **Top of the module:** As in other modules, `' RAS-GENERATED hash=<CRC32>` (§14.7), `Option Explicit` and `Option Compare Binary` are emitted. `Option Private Module` cannot be written in an object module, so it is not emitted.
* **Files with no code:** A file with only comments (as left when created in §14.7.2) and a sheet with no file are treated as "modules with no code" (§12.1).
* In debug runs (§14.10) and tests (§14.12) too, `this` represents that sheet (workbook). A debug run without Excel calls handlers in response to the program's operations (§14.10.8).

#### 12.2.1 ActiveX controls on a sheet

An ActiveX control placed on a sheet (command button, combo box, etc.) is a member of that sheet's module in VBA, and its events are received in the sheet's module. In RAS too, you write this in that sheet's file.

```typescript
// objects/Sheet1.ras
@on("CommandButton1.Click")
function run() {
    this.CommandButton1.caption = "Running…";
    rebuildReport(this.ComboBox1.text);
}

@on("ComboBox1.Change")
function kindChanged() { ... }

@on("TextBox1.KeyDown")
function keyDown(keyCode: MSForms.ReturnInteger, shift: short) {
    if (keyCode.value == vbKeyReturn) this.range("B2").select();
}
```

* **List of controls:** The compiler reads the name and kind (ProgID) of each sheet's controls from the workbook file given by `project.workbook` in `ras.toml`. A control added in Excel becomes usable once you save the workbook.
* **Inserting controls:** Besides Excel, you can also place Microsoft Forms 2.0 controls (command button, combo box, check box, list box, text box, scroll bar, spin button, option button, label, toggle button) on a sheet from "ActiveX Controls" under "Insert" in the Developer ribbon of the sheet preview (§14.14) (`activeX` of `ras book edit`). Names are like Excel's, such as `CommandButton1`. If you place one in the project's workbook, you can immediately write `@on("CommandButton1.Click")` in the sheet's file, and add an event handler from "View Code" on the right-click menu or the Shape Format tab.
* **Reference:** A control is referenced as `this.<control name>`. From other modules, `Sheet1.<control name>`. Write the name exactly as it is in the workbook; it is emitted as is (§15.3.1). The type is the same as for forms, such as `MSForms.CommandButton`, for Microsoft Forms 2.0 controls (those with a ProgID such as `Forms.CommandButton.1`) (§14.11.2), and `object` for other controls. A control that is not on the sheet is an error (`E0202`).
* **Events:** A function marked `@on("<control name>.<event>")` receives the event. The compiler generates in that sheet's module an event procedure with the same argument declarations as the VBE's, named with the event name starting in lowercase to match RAS naming (`Private Sub CommandButton1_click()`, `TextBox1_keyDown`; VBA is case-insensitive), and calls the handler from it. Multiple handlers, re-entry prevention, error display and how arguments are received are the same as for sheet events (§12.2).
  * The usable events are the form control events (§14.11.2), excluding `Enter` / `Exit` / `BeforeUpdate` / `AfterUpdate`, which the form raises, and adding `GotFocus` / `LostFocus`, which the sheet raises.
  * Errors: a control not on the sheet (`E0613`), an event the control does not have (`E0611`), too many arguments (`E0612`), an argument of a type that does not fit (`E0301`), and a function name equal to the generated event procedure name (`CommandButton1_click`) (`E0614`).
  * Events of controls other than Microsoft Forms 2.0 (of unknown kind) are not checked. Write the handler's arguments exactly as in the event procedure declaration the VBE would create (including `byref`). The event procedure is generated with that argument declaration.
  * In a project that does not specify a workbook there is no list of controls, so if the `<name>` in `@on("<name>.<event>")` is neither `Worksheet` nor a variable (§12.2.2), it is treated as a control, the same as "of unknown kind" above. Declare `this.<control name>` in `types/`.
* **Form controls and shapes:** Buttons and shapes that are not ActiveX call a registered macro (`OnAction`) instead of raising an event. In the sheet's file, a function marked `@on("<shape name>.Click")` is called from that macro (you may also register an `export function` directly (§12.2, §12.4)).
  ```typescript
  // objects/Sheet1.ras
  @on("Button 1.Click")
  function button1Click() {
      this.range("A1").value = now();
  }
  ```
  * The compiler generates in that sheet's module a `Public Sub` named after the name Excel gives a new macro (the name's letters, digits and `_`, plus `_click`; `Button 1` → `Button1_click`; if it does not start with a letter, `Shape` is prepended; `_click` starts in lowercase to match RAS naming), and calls the handler from it. Multiple handlers, re-entry prevention and error display are the same as for sheet events. This macro (`Sheet1.Button1_click`) is what gets registered on the shape (adding an event in the sheet preview registers it).
  * If the name is not an ActiveX control of the sheet and the event is `Click`, it is treated as a shape (the list of shapes is not read from the workbook). List and combo boxes (selection) and spin buttons and scroll bars (change) are also `Click`. A name that is not a valid VBA name (`Button 1`) is treated as a shape even in a project that does not specify a workbook. The handler receives no arguments (`E0612`).
* **Debug runs:** In a debug run connected to Excel (§14.10.3), `this.<control name>` operates the actual control. Events raised by Excel cannot be received (§14.10.5). In a debug run without Excel (§14.10.8) and in tests, controls cannot be used (referencing one gives error 438; it is subject to the warning in §14.15).

#### 12.2.2 Events received with `WithEvents`

Events of an object held in a variable (VBA's `WithEvents`) are received with `@on("<variable name>.<event>")`, writing the variable's name. There is no notation corresponding to `WithEvents`; the compiler declares a variable that has an `@on` handler with `WithEvents`.

```typescript
// objects/ThisWorkbook.ras: receives the events of all open workbooks
let app: Excel.Application;

@on("Workbook.Open")
function start() {
    app = application;          // receiving starts at the point of assignment; assigning null stops it
}

@on("app.SheetChange")
function onAnyChange(sh: object, target: Excel.Range) { ... }

@on("app.WorkbookBeforeClose")
function onClose(wb: Excel.Workbook, byref cancel: boolean) { ... }
```

```typescript
// src/watcher.ras: class fields can receive events too (when attaching the same handler to several objects)
export class ButtonWatcher {
    private button: MSForms.CommandButton;

    constructor(button: MSForms.CommandButton) { this.button = button; }

    @on("button.Click")
    private clicked() { msgBox(this.button.caption); }
}
```

* **Where it can be written:** VBA can place `WithEvents` only in object modules, so it is limited to the following variables.
  * Top-level variables in sheet and `ThisWorkbook` files (§12.2) and in a form's code-behind (§14.11.2)
  * Class fields (attach the handler to a method of that class)
  * It cannot be written on top-level variables of `src/` files (variables of a standard module) or on variables inside functions (`E0610`; the message tells you to move it to a class or an `objects/` file).
* **Conditions on the variable (`E0615`):** These follow the restrictions of VBA's `WithEvents`.
  * Write exactly one type, a class type that has events (`Excel.Application`, `Excel.Workbook`, `Excel.Worksheet`, `Excel.Chart`, `Excel.QueryTable`, and controls such as `MSForms.CommandButton`). `object`, `any`, union types, arrays and `Map` are not allowed. Types emitted with late binding (`Scripting`, `VBScript`, and types generated by `ras typegen`; §15.3) are not allowed either (in VBA they become `Object` and cannot receive events).
  * `const` is not allowed (because receiving starts by assignment). `export` is not allowed.
  * For RAS classes, only classes that declare an `event` (see "Class events" below) are eligible. Generic classes are not allowed.
* **Output:** The variable is declared as `Private WithEvents app As Excel.Application`, and for each handler an event procedure with the same declaration as the VBE's (`Private Sub app_SheetChange(ByVal Sh As Object, ByVal Target As Range)`) is generated and the handler is called from it. A variable named in `@on` is excluded from renaming (§13.6).
* **List of events:** The compiler has the events (names and arguments) of `Excel.Application`, `Excel.Workbook`, `Excel.Worksheet`, `Excel.Chart`, `Excel.QueryTable` and Microsoft Forms controls. For Microsoft Forms controls, `Enter` / `Exit` / `BeforeUpdate` / `AfterUpdate`, which the form raises, cannot be received. Events of other classes (such as `Office` classes) are not checked; write the handler's arguments exactly as in the event procedure declaration the VBE would create (the same as "of unknown kind" in §12.2.1).
* Multiple handlers, re-entry prevention, error display and how arguments are received are the same as for sheet events (§12.2). Errors: neither a variable nor a control with that name (`E0613`), an event the type does not have (`E0611`), too many arguments (`E0612`), an argument of a type that does not fit (`E0301`), and a function name equal to the generated event procedure name (`app_SheetChange`) (`E0614`).
* **Name collisions:** The `<name>` in `@on("<name>.<event>")` is looked up in this order: `Worksheet` / `Workbook` / `UserForm` (the sheet, workbook or form of that file), control names, variable names. You cannot declare a variable with the same name as any of these (`E0651`).
* **Debug runs:** In a debug run connected to Excel, events raised by Excel cannot be received (§14.10.5). In a debug run without Excel and in tests, when a variable (class field) refers to the project's workbook, its sheets or `Application`, handlers are called for the events in the table in §14.10.8.
  * For a variable referring to a sheet, the sheet's events (`Change`, etc.) are raised; for a variable referring to a workbook, the workbook's events (`SheetChange`, `BeforeSave`, etc.).
  * For a variable referring to `Application`, the project workbook's events are raised. The workbook's `Sheet…` events are raised under the same name (`SheetChange`), and the workbook's own events under a name with `Workbook` prepended, with the workbook as the first argument (`BeforeSave` → `WorkbookBeforeSave(wb, saveAsUI, cancel)`).
  * The calling order is the sheet and workbook handlers written in the files, followed by the variable handlers (in registration order). Assigning `null` to the variable stops them being called. Handlers of instances of classes that are no longer used are no longer called.
  * Handlers of variables that refer to controls (`MSForms`) are not called.

**Class events (`event`):** Writing `event name(arguments);` in a class makes it an event raised by objects of that class (VBA's `Event`). An event is raised by calling it the same way as a method (VBA's `RaiseEvent`). The receiving side writes `@on("<variable name>.<event>")` for a variable or field of that class's type.

```typescript
// src/Bell.ras
export class Bell {
    event Rang(times: int, byref heard: int);

    ring(times: int): int {
        let heard = 0;
        this.Rang(times, heard);     // RaiseEvent Rang(times, heard)
        return heard;                // the value the receiving side put in the byref argument
    }
}

// objects/Sheet1.ras
let doorBell: Bell;

@on("doorBell.Rang")
function onRang(times: int, byref heard: int) { heard += times; }
```

* **Declaration:** No body is written. A return value, `static`, type parameters, optional arguments, rest arguments and `private` / `protected` cannot be written (`E0619`). `byref` arguments can be used by the handler to return values.
* **Raising:** Besides `this.Rang(...)`, calling `doorBell.Rang(...)` from outside the class also raises it. The handlers are called synchronously, once for each variable that holds that object at that moment. If there is no receiving variable, nothing happens.
* **Output:** The class module gets `Public Event Rang(ByVal times As Long, ByRef heard As Long)` and a procedure that raises the event, `Public Sub RAS_Raise_Rang(…)` (whose body is `RaiseEvent Rang(…)`). A call becomes a call to `RAS_Raise_Rang`. The receiving variable becomes `Private WithEvents doorBell As Bell`, and the event procedure's arguments follow the event's declaration.
* **Running without Excel:** `ras run` / `ras test` call handlers by the same rules.
* **Importing VBA (§14.7.1):** `Public Event …` in a class module becomes `event …;`, and `RaiseEvent name(…)` becomes `this.name(…)`. A class's `Private WithEvents x As …` and `x_event` procedures become a field and a method with `@on("x.event")`.

#### 12.2.3 Event handlers attached at run time (`on` / `addEventListener`)

`@on` decides the correspondence between handler and event at compile time. When it must be decided at run time (attaching the same handling to all text boxes of a form, attaching and detaching depending on conditions, attaching to objects created at run time), call the object's `on`. It corresponds to the DOM's `addEventListener` and jQuery's `on`.

```typescript
// forms/frmEdit.ras
let edited = 0;

@on("UserForm.Initialize")
function init() {
    this.btnOK.on("Click", () => { this.hide(); });
    this.btnCancel.addEventListener("Click", cancel);       // same as on; a function name can be passed too

    // Attach to a collection or array: attaches to every control that has the event. The handler receives which control it is as its first argument
    this.controls.on("KeyDown", (c, keyCode) => { if (keyCode.value == 27) unload(this); });
    [this.btnOK, this.btnCancel].on("MouseMove", (button) => { button.backColor = rgb(220, 235, 255); });

    // Narrow down by kind and attach to all text boxes
    for (const c of this.controls) {
        if (c instanceof MSForms.TextBox) {
            c.on("Change", () => {
                edited++;                                    // event handlers can rewrite module variables (§4)
                c.backColor = c.text == "" ? rgb(255, 230, 230) : rgb(255, 255, 255);
            });
        }
    }
    this.txtName.on("KeyDown", (keyCode, shift) => {         // argument types are determined by the event
        if (keyCode.value == 13) this.btnOK.setFocus();
    });
}

function cancel() {
    unload(this);
}
```

```typescript
// src/watch.ras: sheets, workbook, Application, shapes
export function start() {
    const l = Sheet1.on("Change", (target) => { status(`Changed: ${target.address}`); });
    thisWorkbook.on("BeforeClose", () => confirmClose());    // returning false cancels
    application.on("SheetActivate", (sh) => { console.log(sh.name); });
    l.off();                                                 // detach

    // Shapes and Form Control buttons: sets the macro name in OnAction
    Sheet1.shapes("btnReload").on("Click", reload);
}

function confirmClose(): boolean {
    return msgBox("Close it?", vbYesNo) == vbYes;
}

export function reload() {
    Sheet1.calculate();
}
```

* **Syntax:** `<object>.on("<event>", <handler>)`. `addEventListener` is an alias of `on` and behaves the same.
  * The event name is written as a string literal (case-insensitive). A class is generated for each event, so a name decided at run time cannot be used (`E0616`).
  * The handler is one of an arrow function, a variable of function type, or a function name (`btn.on("Click", ok)`; `on` handlers are the only place where a function name can be written as a value).
  * For a host type whose type definitions have a member of the same name (`on` / `addEventListener`), that member is used.
* **Targets (objects that have events):** Values of types that can be made `WithEvents` with `@on("<variable name>.<event>")` (§12.2.2).
  * Controls such as `MSForms.CommandButton` (controls of a form, ActiveX controls on a sheet (§12.2.1)), `Excel.Application`, `Excel.Workbook`, `Excel.Worksheet`, `Excel.Chart`, `Excel.QueryTable`. `thisWorkbook`, sheet code names (`Sheet1`), and the `this` of sheet and `ThisWorkbook` files are also targets.
  * The usable events are the same as the "List of events" in §12.2.2. For controls, `Enter` / `Exit` / `BeforeUpdate` / `AfterUpdate`, which the form raises, and `GotFocus` / `LostFocus`, which the sheet raises, cannot be received (receive them with `@on("<control name>.<event>")`). A nonexistent event is `E0611`.
  * It can also be attached to `MSForms.Control` (the elements of `this.controls`). The kind of control is decided at run time, so it attaches only to controls of kinds that have that event; for kinds that do not (such as `Change` on a `Label`) it does nothing and returns `null`. The usable events are those that some control has. The arguments the handler can receive are limited to the leading part common to all kinds that have the event (`Click` takes no arguments, since only `MultiPage` / `TabStrip` pass `index`).
  * The form's own events are received with `@on("UserForm.<event>")`. It cannot be attached to classes whose events are unknown (`Excel.Range`, `Office` classes, etc.) (`E0616`). `on(…)` on an `object` or `any` value is a late-bound call like other members, and attaches no event handler (write a type on the variable, or narrow with `instanceof`).
* **Targets (arrays and collections):** Arrays of objects of the above types (`MSForms.TextBox[]`, `Excel.Worksheet[]`, `MSForms.Control[]`) and host collections that have them as elements (`this.controls`, `book.worksheets`, `ws.shapes`). It is attached to all members (for `MSForms.Control` members, only those that have the event).
  * The handler **receives the member as its first argument**, followed by the event's arguments (`this.controls.on("KeyDown", (c, keyCode, shift) => …)`). Either can be omitted from the end. An `OnAction` macro receives no arguments.
  * There is no return value (`void`). To detach individually, call `on` for each member with `for...of` and keep the return values. Handlers attached in a form's code-behind are detached when the form closes.
  * It is attached to the members at the time of the call. Controls or sheets added later are not covered.
* **Targets (objects that have `OnAction`):** Values of types that have an `onAction` property, such as `Excel.Shape` (shapes, Form Control buttons). The only event is `Click`, and the handler is written as the **name of a function that can be a macro** (an `export function` in a `src/` or `objects/` file with no arguments and no return value, or a function marked `@macro`; §12.4). Arrow functions, variables of function type and form functions cannot be written (`E0617`), because Excel stores the macro's name in the workbook. There is no return value (`void`). To detach it, assign `onAction = ""`.
* **Handler arguments:** They receive the event's arguments in order from the first, and can be omitted (the same as `@on`). The types of an arrow function's arguments are determined from the event's arguments (`Integer` is `short`, `Range` is `Excel.Range`, `MSForms.ReturnBoolean` stays as is). Too many arguments is an error (`E0612`). `byref` arguments cannot be written.
* **Cancelling:** For events that receive `Cancel As Boolean` as `ByRef` (Excel events such as `Workbook.BeforeClose` and `Worksheet.BeforeDoubleClick`), the event is cancelled if the handler returns `false` (`Cancel = True`; the same as jQuery). If it returns any value other than `false`, or returns no value, nothing happens. For events that receive `MSForms.ReturnBoolean` (such as a control's `DblClick`), cancel with `cancel.value = true`, as with `@on`.
* **Return value:** A `RAS_Listener` representing the attached handler. `off()` detaches it (it is not called afterwards; calling it any number of times is fine).
* **How long it is called:**
  * **Handlers attached in a form's code-behind** (even if the target is not a control of that form) are detached when that form closes (`Terminate`). The next time the form is loaded, `Initialize` is called again, so attach them again there.
  * **Handlers attached anywhere else** are called until you call `off()` or the state of the VBA project is reset (just as variables vanish on a reset, the attached handlers vanish too). To receive events for as long as the workbook is open, attach them in a `@on("Workbook.Open")` handler or an `@init` function (§12.3).
  * Any number of handlers can be attached to the same event of the same object. Attaching the same handler twice calls it twice.
  * `OnAction` is saved in the workbook, so it remains after the workbook is reopened.
* **Order, re-entry, errors:** In debug runs and tests, handlers attached with `on` are called after the `@on` handlers, in the order they were attached. In Excel, the order is decided by the object that raises the event (normally the order of connection, but not guaranteed). While a handler is running, the same event raised by that handler itself is ignored (per attached handler). Errors that are not caught are shown in RAS's error dialog, as with `@on`.
* **Choosing between this and `@on`:** Write events of fixed controls of forms and sheets with `@on` (it is a declaration, so there is no forgetting to attach or detach, and no class is generated). Use `on` when the target or the event is decided at run time.
* **Output:** For each used pair of "class and event", one class module `RAS_On_<class>_<event>` is generated (a name longer than 31 characters has its tail replaced with a hash). The handler is passed as an object of the same class as an escaping arrow function (§4.3) (`RAS_Lambda_…`, method `Apply`) (when a function name is written, a class that just calls that function is generated; the "slow because converted to a class" hint `I0641` is not emitted). The runtime (`RAS_Listen`) keeps the attached handlers alive in a `Collection`. Handlers attached in form code are detached by `RAS_UnlistenOwner Me` in the `UserForm_Terminate` that the compiler adds.

  ```vb
  ' init in forms/frmEdit.ras (excerpt)
      Set ras_t1 = New RAS_Lambda_001
      Set ras_t1.Captured_Me = Me
      RAS_Listen New RAS_On_CommandButton_Click, Me.btnOK, ras_t1, 0&, Me
  ```

  ```vb
  ' RAS_On_CommandButton_Click.cls
  Private WithEvents ras_target As MSForms.CommandButton
  Private ras_handler As Object
  Private ras_argc As Long
  Private ras_busy As Boolean
  Public RAS_Owner As Object

  Public Sub RAS_Bind(ByVal target As Object, ByVal handler As Object, ByVal argc As Long, ByVal owner As Object)
      Set ras_target = target
      Set ras_handler = handler
      ras_argc = argc
      Set RAS_Owner = owner
  End Sub

  Public Sub Off()
      Set ras_target = Nothing
      Set ras_handler = Nothing
      Set RAS_Owner = Nothing
      RAS_Unlisten Me
  End Sub

  Private Sub ras_target_Click()
      If ras_busy Or ras_handler Is Nothing Then Exit Sub
      On Error GoTo RAS_OnError
      ras_busy = True
      ras_handler.Apply
      ras_busy = False
      Exit Sub
  RAS_OnError:
      ras_busy = False
      RAS_EventError "CommandButton.Click", Err.Number, Err.Source, Err.Description
  End Sub
  ```

  * When handlers that take different numbers of arguments exist for the same "class and event", the event procedure dispatches among them with `Select Case ras_argc`.
  * For events that receive `Cancel` as `ByRef`, the call is `If RAS_Cancels(ras_handler.Apply(…)) Then Cancel = True`.
  * For `MSForms.Control` and arrays and collections, the target class is decided at run time. For each event, `RAS_OnAny_<event>`, which chooses the listener class by `TypeName`, and `RAS_OnEach_<event>`, which enumerates the members and calls it, are generated in the standard module `RAS_Events` (`TypeOf … Is` is not used: `CheckBox`, `OptionButton` and `ToggleButton` share an interface and cannot be told apart). Handlers that receive the member are distinguished by adding 256 to `ras_argc`, and are called like `ras_handler.Apply ras_target, KeyCode`.

    ```vb
    ' form:  RAS_OnEach_KeyDown Me.Controls, ras_t1, 257&, Me
    Public Function RAS_OnAny_KeyDown(ByVal target As Object, ByVal handler As Object, ByVal argc As Long, ByVal owner As Object) As Object
        Select Case TypeName(target)
        Case "CheckBox"
            Set RAS_OnAny_KeyDown = RAS_Listen(New RAS_On_CheckBox_KeyDown, target, handler, argc, owner)
        Case "ComboBox"
            …
        End Select
    End Function

    Public Sub RAS_OnEach_KeyDown(ByRef targets As Variant, ByVal handler As Object, ByVal argc As Long, ByVal owner As Object)
        Dim t As Variant
        If IsArray(targets) Then
            If RAS_Len(targets) = 0& Then Exit Sub
        End If
        For Each t In targets
            RAS_OnAny_KeyDown t, handler, argc, owner
        Next t
    End Sub
    ```
  * `OnAction` is emitted as `shape.OnAction = RAS_MacroName("Report.reload")` (for arrays and collections, `RAS_OnActionEach shapes, RAS_MacroName(…)`). `RAS_MacroName` returns a name with the workbook name attached (`'Book.xlsm'!Report.reload`) so that it can be called whichever workbook is active.
* **Debug runs and tests:** In a form's debug run (§14.10.7), handlers attached to the form's controls are called on the same triggers as `@on` handlers. In a debug run without Excel (§14.10.8) and in tests, handlers attached to the project's workbook, its sheets and `Application` are called by the same rules as the variable handlers in §12.2.2. In a debug run connected to Excel, events raised by Excel cannot be received (§14.10.5). `OnAction` is set to a name without the workbook name (`Report.reload`).

### 12.3 Initialization guarantee (`@init`)

An `@init` function is run "exactly once for each state of the VBA project".

If you write initialization only in `Workbook_Open`, it is not run, or fails, in the following cases:

* Environment and timing differences when the workbook is opened with macros disabled or in Protected View and the user later presses "Enable Content" / "Enable Editing" (for example, the window is not ready so `ActiveWindow` and the like cannot be used)
* `Application.EnableEvents = False` is left over because of an error in another macro
* The workbook was opened while holding Shift, or opened with `Workbooks.Open` from another workbook's VBA (`Auto_Open` is not called)
* A **state reset** from editing code in the VBE, an uncaught error, or `End` cleared global variables (such as the ribbon's `IRibbonUI` reference)

RAS calls `RAS_EnsureInit` from all of the following paths, and limits it to once with an initialized flag.

1. `Workbook_Open`. It initializes right there and calls the `@on("Workbook.Open")` handlers. However, if the workbook is leaving Protected View ("Enable Editing"), it is deferred until the next `Workbook_Activate` / `Workbook_WindowActivate`. This is because `Workbook_Open` at that moment occurs before the Protected View workbook closes, and object model calls (such as `Range.Select`) fail with error 1004 (the same as the workaround for Microsoft's "Object Model calls may fail from WorkbookOpen event when exiting Protected View"; whether the workbook is in Protected View is checked with `Application.ProtectedViewWindows`). Deferring with `Application.OnTime` is not used: if the workbook is closed before the scheduled call, Excel reopens the workbook to make the call (for example when it was opened and immediately closed inside a macro), and the schedule cannot be cancelled from an event that fires while closing
2. `Auto_Open`
3. `Workbook_Activate` / `Workbook_WindowActivate` (the handlers deferred in 1 are also called here)
4. The beginning of every macro entry point (`@macro` / argument-less `export`ed Subs, button and ribbon callbacks)
5. The ribbon's `onLoad` callback

The calls from `Workbook_Open` / `Workbook_Activate` / `Workbook_WindowActivate` are boilerplate that the compiler adds to the `ThisWorkbook` module (§12.1.1). They are written to `ThisWorkbook` even in a project that has no `objects/ThisWorkbook.ras` (no code).

If `EnableEvents` is left as `False` during initialization, a warning is logged and it is set back to `True` (this can be disabled in `ras.toml`).

### 12.4 Automatic wrapping of macro entry points

The following is added automatically to functions that can be called directly by the user (macro entry points).

* A `RAS_EnsureInit` call
* Re-entry prevention (`RAS_Busy`, §10.4.5) and setting `Application.EnableCancelKey = xlErrorHandler`
* A top-level error handler: restores application state (§10.2), then shows an error dialog with the RAS source location (suppressed with `@silent`, replaced with `@onError(handler)`)

### 12.5 The ribbon (`@ribbon`)

The ribbon of the workbook is written in `ribbon.xml` at the root of the project (Office's Custom UI XML), and its callbacks as functions with `@ribbon` in modules under `src/`.

```xml
<!-- ribbon.xml -->
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui" onLoad="onLoad">
  <ribbon><tabs><tab id="rasTab" label="Reports">
    <group id="main" label="Run">
      <button id="run" label="Run" size="large" imageMso="HappyFace" onAction="run"/>
      <toggleButton id="detail" getLabel="getLabel" onAction="toggleDetail"/>
    </group>
  </tab></tabs></ribbon>
</customUI>
```

```typescript
// src/ribbon.ras
let detail = false;

@ribbon
function onLoad(ribbon: Office.IRibbonUI) {
}

@ribbon
function run(control: Office.IRibbonControl) {
    Report.build();
}

@ribbon
function toggleDetail(control: Office.IRibbonControl, pressed: boolean) {
    detail = pressed;
    ribbonUI().invalidateControl("detail");   // makes getLabel be called again
}

@ribbon
function getLabel(control: Office.IRibbonControl): string {
    return detail ? "Detail: on" : "Detail: off";
}
```

* **Callbacks:** A function with `@ribbon` becomes a `Public` procedure that Excel calls by the name written in the ribbon XML (it can only be written in a standard module under `src/`; `E0650` of §12.2, `E0632` of §14.11). Its arguments follow the shape of the Office callback (`(control: Office.IRibbonControl)` for the `onAction` of a button, `(control, pressed: boolean)` for a toggle button or check box, `(ribbon: Office.IRibbonUI)` for `onLoad`). The XML names the function as it is (`onAction="run"`, or `ModuleName.functionName`).
* **Callbacks that give a value:** Callbacks for which Office receives the value in a last `ByRef` argument (`returnedVal`) — `getLabel`, `getEnabled`, `getPressed`, `getImage`, `getItemCount`, `loadImage` and so on — return it. RAS emits the function under the name `RAS_Rb_<name>` and adds the `Public Sub <name>(arguments…, ByRef returnedVal)` Excel calls. RAS code calls the function as an ordinary function.
* **Macro entry wrapping:** Callbacks are wrapped like the macro entry points of §12.4 (`RAS_EnsureInit`, the top-level error handler; `@silent` / `@onError` can be used). Callbacks that give a value and `onLoad` have no reentry guard, as with `@reentrant`, because Excel calls them while a macro runs too. They take arguments, so they are not in Excel's macro list.
* **Keeping and restoring the `IRibbonUI`:** A `@ribbon` function that takes an `Office.IRibbonUI` argument (`onLoad`) keeps the reference it receives in a variable and in the hidden name `RAS_RibbonPtr` of the workbook (the address from `ObjPtr`; the workbook's `Saved` does not change). `ribbonUI()` returns it, and when a reset of the VBA project (§12.3) has cleared the variable, restores it from the address in the name with `CopyMemory` (with the declarations for both 32-bit and 64-bit of §11). It is `null` until `onLoad` has been called, and always `null` in debug runs and tests without Excel (§14.10) (RAS on web (§14.10.11) draws the ribbon and calls `onLoad`: from then on it is the `IRibbonUI` given to it).
* **What cannot be written (`E0163`):** `@ribbon` together with `@macro`, `@on`, `@init` or `@udf`; generic functions; `byref`, `...` and `this` arguments.
* **Writing into the workbook:** `ras pack` writes `ribbon.xml` into the Custom UI part of the workbook (Office 2010 and later's `customUI/customUI14.xml` when the namespace is `http://schemas.microsoft.com/office/2009/07/customui`, Office 2007's `customUI/customUI.xml` for `…/2006/01/customui`; a ribbon of the other version is removed). Nothing is written when the workbook already has the same text. A root element other than `customUI` is an error. A callback the XML names (`onLoad`, `onAction`, `onChange`, `loadImage`, `get…`) that is no `@ribbon` function, or that differs in whether it gives a value, is warned about (a procedure written in a `vba` block (§14.7.4) is warned about too). Without `ribbon.xml`, the ribbon of the workbook is left as it is (to remove a ribbon, remove it with an editor outside Excel). The sync (`ras sync` / `ras watch`) does not write it, because the ribbon of a workbook open in Excel cannot be changed.
* **Extracting:** `ras unpack` extracts the ribbon of the workbook into `ribbon.xml` when the project has none, and warns when the project's differs.
* Custom pictures (the `image` attribute and the parts of its pictures) are not handled. Use the built-in pictures of `imageMso`, or return a picture from `loadPicture` (an `object`) from `getImage` / `loadImage`.

---

## 13. Automatically avoiding VBA pitfalls

The compiler and runtime avoid the following automatically, without the user having to think about them.

### 13.1 Declarations and initialization

* **`Dim` inside a loop is not reinitialized:** VBA's `Dim` is initialized only once per procedure. RAS hoists all declarations to the top of the procedure and explicitly assigns an initial value (`0`, `""`, `Nothing`, `Erase`, etc.) at the declaration position in the RAS source.
* **In `Dim a, b As Long`, `a` becomes `Variant`:** One variable per line is emitted.
* **Auto-instantiation with `Dim x As New Foo`:** Not used. `new Foo()` is always converted to `Set x = New Foo`.
* **Block scope:** If RAS block-scoped variables have duplicate names, they are renamed on output (`x`, `x_2`).

### 13.2 Operations and evaluation

* **`And` / `Or` do not short-circuit:** `&&` / `||` are converted to nested `If`s and temporary variables.
* **`IIf` evaluates both sides:** The ternary operator is converted to an `If` statement, and `IIf` is not used.
* **Type of integer literals:** VBA regards small integer literals as `Integer`, so `300 * 200` overflows. Type suffixes are always added to numeric literals (§2.2). Operations between `short`s are promoted to `int` (§2.3).
* **`True = -1`:** Converting a boolean to a number, such as `b as int`, is converted to `-CLng(b)` so that it gives `1` / `0` (the same value as C#'s `b ? 1 : 0`).
* **`Mod` rounds real numbers before computing:** `%` becomes `Mod` if the operands are integer types, and otherwise the runtime `RAS_FMod` (§2.3).
* **`Round` uses banker's rounding:** `Math.round` is converted to a runtime function that rounds half away from zero (equivalent to `MidpointRounding.AwayFromZero`). `Math.bankersRound` lets you choose VBA-compatible (round half to even) rounding.
* **`/` and `\`:** `/` between integers is converted to `\`, otherwise to `/` (§2.3). VBA's `\` rounds real operands with banker's rounding before dividing, so integer division involving reals is not emitted.
* **`==` / `===`:** `Is` for objects, `=` otherwise. Comparison with `null` / `undefined` is `Is Nothing` for object types, and `RAS_IsNullish` for `any` (which tests `IsEmpty`, `IsNull` and `Is Nothing`).
* **Implicit calls of default members:** When `rng` is used as a value, `.Value` is explicitly emitted.

### 13.3 Strings, arrays and collections

* **Strings are 0-based in RAS:** `s.substring(i, j)`, `s[i]` and `s.indexOf(x)` are automatically adjusted to the 1-based `Mid$` and `InStr`.
* **Arrays are always 0-based:** So as not to depend on `Option Base`, array creation always states the lower bound explicitly (`ReDim a(0 To n - 1)`). The exceptions are only arrays held in `any` so that they can be handled with the same subscripts as hand-written VBA (arrays created with `redim(a, 1, n)`, and the multi-cell `range.value`), whose subscripts stay as in VBA (§4.6).
* **`UBound` on an empty array is an error:** `arr.length` is converted to the runtime `RAS_Len` (which returns 0 even for unallocated or `Erase`d arrays). A length-0 guard is added when converting `For`.
* **`ReDim Preserve` is O(n²):** `push` inside a loop is converted to a capacity-doubling scheme (it keeps a private capacity variable and trims to the real size after the loop).
* **`Collection` is 1-based:** The RAS `Collection` wrapper is 0-based and adjusts subscripts.
* **`Scripting.Dictionary`:** Created with late binding (`CreateObject`) so it does not depend on a reference setting. Provided as the `Map<K, V>` type.
* **`WorksheetFunction.Match` and the like raise a run-time error when nothing is found:** RAS's `Excel.match()` and the like use `Application.Match` and return error values converted to `null`.
* **Comparing cell error values raises a run-time error:** If you compare an error value such as `#N/A` (a `Variant` of `vbError`) with `=` or `<`, or perform arithmetic or type conversion on it, VBA raises run-time error 13 (Type mismatch). It occurs only when the value is an error value, so it is hard to find in tests. RAS represents such values with the type `cellValue`, and warns about places that use one without checking (`W0313`, §2.6.6). `Excel.errorToNull(v)` (runtime `RAS_ErrorToNull`) returns an error value as `null` (`Empty`) and returns other values as they are. For an array (including 2D arrays and arrays of arrays), it returns a copy with error-value elements set to `null` (`Excel.errorToNull(ws.range("A1:C9").toArray())`). For assignment to a variable (`const rows = Excel.errorToNull(...)`, `x = Excel.errorToNull(...)`), it rewrites the copy made by the assignment in place (`RAS_ErrorToNullInPlace rows` after `rows = RAS_Read2D(...)`), so no extra array copy is made. Add a default with `??` (`Excel.errorToNull(v) ?? ""`). The return type is the argument's type with `cellValue` replaced by `any` (`cellValue` → `any`, `cellValue[][]` → `any[][]`). `==` on union types (`RAS_UnionEq`) treats error values as a different kind of value, and compares error values with each other by error number (§2.6.2).
* **`Range.Find` carries settings over:** The `find()` wrapper explicitly specifies all arguments (`LookAt`, `LookIn`, `MatchCase`, etc.) every time.

### 13.4 References to sheets and Ranges

* **Unqualified `cells` / `range`:** In VBA's `ws.Range(Cells(1, 1), Cells(2, 2))`, the inner `Cells` refers to the ActiveSheet and causes an error. In RAS, unqualified `cells` / `range` inside the arguments of `ws.range(...)` are automatically qualified with `ws`. Other unqualified uses give a warning.
* **References to sheets:** Code names are recommended over name strings (`worksheets("Sheet1")`), and code names are completed with types. The result of `worksheets(...)` is treated as `Excel.Worksheet` (it is `Object` in the type library; §4.4).
* **Inside a sheet file:** In a VBA sheet module, an unqualified `Range` refers to that sheet, but in RAS an unqualified `range` / `cells` gives a warning even inside `objects/Sheet1.ras`; write `this.range(...)` (§12.2). Importing hand-written VBA (§14.7.1) converts it with `this.` added.
* **Partial matches of sheet names (`W0316`):** A place that looks for a sheet's name (the `name` of a `Worksheet` / `Chart`, or a local variable initialized with it) with a string literal through `inStr` / `inStrRev`, `includes` / `indexOf` / `lastIndexOf` / `startsWith` / `endsWith`, a `like` pattern that starts or ends with `*`, or a regular expression literal not enclosed in `^…$` (`test` / `execute`; also a local variable initialized with the literal) is warned about: it also matches another sheet whose name contains the same text ("Light control" for "Light"), and which one it takes depends on the order of the sheets. The message shows the comparison of the whole name (`ws.name == "Light"`). When the names of the workbook's sheets are known (the `workbook` of `ras.toml` could be read) and the pattern matches two or more sheets, it names them (for a regular expression, only one without special characters). No warnings are issued in test files.
* **`Range.find` without `lookAt` (`W0317`):** Without `lookAt`, the search uses the setting of the last search (a partial match, `xlPart`, by default), so "Qty" also finds a cell "Qty unit". A `Range.find` whose value is a string literal without `*` and which gives `lookAt` neither by name nor as the fourth argument is warned about. The message shows `lookAt: xlWhole`, and `ws.find("…")` (§9.4) to find a heading.

### 13.5 Control flow

* **There is no `continue`:** Converted to `GoTo RAS_Continue_N`.
* **`break label` in nested loops:** `Exit For` can leave only one level, so it is converted to `GoTo`.
* **`switch` fall-through:** Converted to `Select Case`, and `case`s with fall-through are expressed with `GoTo`. `case` comparison has `===` semantics.

### 13.6 Identifiers

* **Case insensitivity:** VBA does not distinguish case, and the VBE rewrites all modules to the case used at declaration (if you name a variable `Value`, every `.value` is rewritten, and so on). RAS makes identifiers that differ only in case an error. In addition, when a local variable name collides with a VBA built-in member name (`Value`, `Name`, `Count`, `Item`, etc.) or a global of the bundled type definitions (`Range`, `Workbooks`, `Left`, etc.), it is renamed automatically (`value` → `value_`, `const range = ws.range("A1")` → `range_`).
* **Spelling of host names:** RAS source uses camelCase (`ws.cells`), and the generated VBA uses the type library's spelling (`ws.Cells`) (§15.3.1).
* **Collisions with reserved words and built-in function names:** Identifiers with the same name as `Date`, `Name`, `Type`, `Error`, `Len`, etc. are renamed automatically. When a module's function or variable has the same name as a VBA function (`Left`, `Trim`, `Format`, `Replace`, etc.), a trailing `_` is added too (`function left()` → `left_`; the macro name also becomes `left_`). Otherwise the VBA function would be hidden across the whole project, and a call such as `Left$(s, 1)` would be a compile error. Class members are excluded. A module's function or variable whose name starts with `RAS_` also gets a trailing `_` (`function RAS_Len()` → `RAS_Len_`): with the same name as a public procedure of the runtime, every call of it would be an ambiguous-name compile error.
* **Collisions of public names:** When several modules have `Public` functions with the same name, calls are always emitted qualified as `module name.function name`.
* **Names hiding a module:** The `Module` of `Module.function` means a member, variable or parameter of the same name (case does not count) where it is written (`Text.splitBy` in a class with a field `text` is `splitBy` of `text`, a compile error). In the module of a sheet, of `ThisWorkbook` or of a form, so do the members of that object (of Excel's `Worksheet` and `Workbook`, and of a form, also those the type definitions leave out) and the names of its controls (the standard module `Shapes` of `src/shapes.ras` is `Me.Shapes` in a sheet's module: run-time error 438). Then the function is written without the qualifier. When the function's name is hidden there too, or another module has the same name so it is not decided, it is an error (`E0644`).
* **Names specified as strings:** Handler names generated for `Application.Run "name"`, `OnTime`, ribbon callbacks and `@on` are checked for existence, and excluded from renaming and inline removal.

### 13.7 Character encoding

* VBE code modules are saved in the system code page (CP932 on Japanese systems). Characters that cannot be represented in the code page turn into `?`. RAS automatically converts unrepresentable characters in string literals to concatenations of `ChrW(&H...)`, and unrepresentable characters in comments to `\u{...}` notation. Characters that CP932 stores as other ones (`−` U+2212 as `－` U+FF0D, `〜` U+301C as `～` U+FF5E, `‖` as `∥`, `¢` `£` `¬` as their full-width forms) are written as Excel reads them back (so that the drift check of §14.7 matches the stored code).
* The output's target code page is specified by `target.codepage` in `ras.toml` (default `932`).
* The `.bas` / `.cls` files in `build/` are output in the target code page with CRLF. The VBE's "Import File" reads a file in **the ANSI code page of the running Windows** (`GetACP()`) and does not look at the `VBA project's code page`, so importing manually on a PC whose locale differs from `target.codepage` garbles the text. Also, a `.cls` with LF-only line endings is imported by the VBE as a standard module, not a class. Use `ras pack` instead of manual import (offline writing explicitly specifies the project's code page, so this problem does not occur).

### 13.8 Structural limits of VBA

* **64 KB limit per procedure:** VBA keeps the compiled code of each procedure within 64KB (beyond that, compiling in Excel stops with "Procedure too large"). The compiled size is not known until Excel compiles it, and 64-bit Office makes it larger than 32-bit, so it is estimated from the generated VBA: the sum of the bytes of the procedure's lines (their size in the code page; a character outside ASCII counts as 2), not counting indentation and lines that are only comments.
  * Inline expansion stops once the expansions in one procedure are over 24,000 bytes (§8.2).
  * Over 30,000 bytes is warning `W0903`, over 60,000 bytes error `E0903`, from every command that generates VBA (`ras build`, `ras check` and so on). The diagnostic points to the RAS function the procedure comes from and, when inline expansions take a quarter of the size or more, names the functions expanded with how many times and how large (the 3 largest) and suggests `noinline`.
* **Limit of 24 `_` line continuations:** Long expressions are split into temporary variables.
* **1023-character limit per line:** Long string literals are split into concatenations.
* **Check of the generated VBA:** `ras build` (and every command that generates VBA: `check`, `pack`…) checks the generated modules under the conditions of 32-bit and 64-bit Office (`VBA7` true, `Win64` false and true; `#If` / `#ElseIf` / `#Else` are resolved). It checks that the blocks (`Sub` / `Function` / `Property`, `If`, `For`, `Do`, `While`, `Select Case`, `With`, `Type`, `Enum`) match, that no name is declared twice in a module or a procedure (a `Property Get` and its `Let` / `Set` share a name), that string literals and parentheses match on each line, that every `Declare` is `PtrSafe` on 64-bit, and the 1023 characters per line and 24 line continuations; a problem is a defect of the compiler and is reported as the error `E0904` (at most 5 per module). The grammar of expressions itself is not checked.
* **Limit on local variables:** Temporary variables added by hoisting and expansion are reused per type (those whose lifetimes do not overlap).
* **Public array fields of classes:** A VBA class module cannot make an array `Public`, and a public field looks like a property from outside, so changes made through `obj.items` are made to a copy (`ReDim Preserve obj.items(…)` is a compile error, `obj.items(0) = 1` changes nothing, and a field passed to a `byref` argument is not written back). RAS keeps a public array field (`any[]` too) in a private variable `f_<name>` and generates the following properties: `<name>` for the whole array (Get / Let; `Variant`), `RAS_<name>(i[, j])` for an element (Get / Let / Set), and `RAS_Len_<name>` for the length. Usage from outside the class is emitted as follows (inside the class, `f_<name>` is used directly).
  * Reading and writing elements (`b.items[0] = 1`, `b.items[i]`) and the length (`b.items.length`): the element and length properties (`b.RAS_items(0) = 1&`, `b.RAS_Len_items`).
  * Operations that change the array (the `ReDim Preserve` of `push` / `pop`, the `Erase` of `clear()`) and passing the array to a procedure (`RAS_Sort` of `b.items.sort()`, `byref` arguments, typed array arguments): done on a local copy and written back at the end (`t = b.items` … `b.items = t`). As a result, calling `push` from outside the class inside a loop takes time proportional to the number of elements every time. When adding many, add them with a class method (no copy is made inside a method).
  * Elements and public fields passed to a `byref` argument (`inc(b.items[0])`, `inc(b.count)`): passed in a local variable and written back after the call.
  * Anything else (`const xs = b.items`, `for (const x of b.items)`): the whole-array property (a copy).

---

## 14. Excel sync (live sync / offline writing)

### 14.1 Purpose and approach

* Even while Excel is running, a `.ras` save is reflected in the target workbook's VBA project within a few hundred milliseconds.
* The conventional "export to a file → `VBComponents.Import`" approach is slow because of disk I/O and one COM call per module. Instead, we use **bulk transfer through shared memory (a memory-mapped file), with an add-in inside Excel rewriting the code modules directly from the VBA side**.

### 14.2 Components

> **Implementation note (current version):** The current implementation uses neither RASBridge nor shared memory. ras (`ras sync` / `ras watch` / the sync thread of the LSP server) operates the VBE object model (`VBComponents`, `CodeModule`) directly through COM. The connection (step 1 of §14.3), the application rules (§14.6), and the handling of drift (§14.7) are as described in this section and the following ones; read "Bridge" as "ras's sync thread". The transfer through shared memory (§14.4) and the Bridge-side polling (§14.5) will be added later as a speed-up of the same rules.

* **`ras watch` (or the sync thread inside the LSP server):** Detects changes, builds incrementally, and writes the diff to shared memory.
* **RASBridge.xlam:** An Excel add-in installed by `ras setup` (written and built with RAS itself). It reads shared memory, rewrites the `VBProject`, and writes the result back to shared memory.
* **Prerequisite:** "Trust access to the VBA project object model" must be enabled. `ras setup` sets it with the user's consent. For `ras setup` in the current version, see §14.9.6.

### 14.3 Connection

1. Find the workbook given in the `workbook` key of `ras.toml` (full path) by enumerating the running Excel instances from the COM ROT (Running Object Table). Multiple instances are supported.
2. If it is found, create the shared memory `Local\RAS.<workspaceId>` (`workspaceId` is generated from the workbook's full path and a random session token) and call `Application.Run "RASBridge.xlam!RAS_Connect", <name>, <token>` through COM.
3. If the workbook is not open: `ras watch` waits and connects when the workbook is opened (notified from RASBridge's `Application.WorkbookOpen` event). `ras pack` writes directly to the file (§14.9).

### 14.4 Shared memory layout

```
Offset  Size  Contents
0       4     magic "RAS1"
4       4     protocol version
8       8     writer sequence number (incremented by ras)
16      8     acknowledged sequence number (incremented by the Bridge)
24      4     state (0=empty, 1=sent, 2=applying, 3=done, 4=failed)
28      4     payload length (bytes)
32      ...   payload
```

* The default size is 64 MB (changeable in `ras.toml`).
* The payload is UTF-16LE. On the VBA side it is copied with `OpenFileMappingW` / `MapViewOfFile` / `RtlMoveMemory` directly into the `StrPtr` area of a `String` allocated with `Space$(n)`, so the string conversion cost is almost zero.
* The payload is a sequence of per-module records: `{operation (create/update/delete), module kind, module name, content hash, body}`.

### 14.5 Notification

* **Push (primary):** After writing, ras calls `Application.Run "RASBridge.xlam!RAS_Pull"` through COM. If the call is rejected because Excel is in cell-edit mode or showing a modal dialog (`RPC_E_CALL_REJECTED`, etc.), it is retried with exponential backoff.
* **Polling (secondary):** The Bridge checks only the sequence number every second with `Application.OnTime`, so nothing is missed even if pushes keep failing.
* Only a short notification is sent through COM; the code itself is always passed through shared memory.
* The macro name passed to `Application.Run` must always carry the workbook name, in the form `'<workbook name>'!<procedure>` (a `'` in the workbook name is doubled to `''`). Without it, error 1004 occurs when another workbook is active.
* `Application.Run` does not return while a modal dialog is displayed. The caller must always combine it with the dialog monitoring of §14.10.6 and report the contents of the dialog.

### 14.6 Application by the Bridge

* **Standard modules and existing class modules:** `CodeModule.DeleteLines 1, CountOfLines` → `CodeModule.AddFromString body`. Do not use `VBComponents.Remove` → `Import` (`Remove` is deferred until the macro ends, so re-creating a module with the same name leads to the trap of getting a different name such as `Module11`).
* **Always delete all lines before writing, even for new modules:** On PCs where the VBE option "Require Variable Declaration" is enabled, a module created with `VBComponents.Add` already contains one `Option Explicit` line (it is empty on PCs where the option is disabled). Calling `AddFromString` as is would duplicate the `Option Explicit` of the generated code and cause a compile error. So, whether the module is new or existing, if `CountOfLines > 0`, call `DeleteLines` before writing. This does not depend on the user's VBE settings.
* **New classes and classes involving attribute changes:** `AddFromString` cannot set `Attribute` lines (`VB_PredeclaredId`, etc.), so only in this case the module is `Import`ed through a temporary file. The temporary file is written with **CRLF** and the **ANSI code page of the running Windows** (`GetACP()`, not `target.codepage`). A `.cls` with LF only is imported as a standard module, and a different code page garbles the text (§13.7).
* **Check the result of `Import` / `Remove`:** If the component name after `Import` differs from the requested name (for example because a component with the same name remained and the new one became `Foo1`), delete the imported component and treat it as a failure. If `Remove` fails, do not proceed to `Import`.
* **Document modules (`ThisWorkbook`, sheets):** As with standard modules, delete all lines of the code module, then write the code generated from the corresponding file (§12.2). (`Attribute` lines do not appear in the `CodeModule`, so they stay unchanged.) The RAS-managed region that rewrote only part of a module (`'--- RAS BEGIN ---` / `'--- RAS END ---`) has been removed.
  * **Files without code:** A module with a `RAS-GENERATED` line (one RAS generated earlier) has all its lines deleted and becomes empty.
  * **Sheets without a file:** Among modules with a `RAS-GENERATED` line, one that this project's sync wrote earlier (`build/sync/<code name>.vba` exists; §14.7.3) is regarded as having had its file deleted, and all its lines are deleted so it becomes empty. Any other is regarded as belonging to a duplicated sheet (`Worksheet.Copy` also duplicates the module's code), and the source file is duplicated (§14.7.2). If the source cannot be determined, the module is left as is without writing, and shown in the sync result (the code is never deleted). The warning tells the possible origins apart: a copy of the sheet whose module holds the same code, if the workbook has one; for the module of `ThisWorkbook` (which a sheet copy cannot produce), code another RAS project wrote into the workbook, or that this project wrote before `build/sync/` was deleted (if the modules that code calls are not in the workbook, VBA reports a compile error); for a sheet that is neither, both possibilities. `--overwrite` removes code this project does not use.
  * **Modules with hand-written code remaining:** A module with no `RAS-GENERATED` line that has code other than `Option` statements and comments first becomes a candidate for import (§14.7.1). If import is disabled, or the corresponding file already has code so it cannot be imported, it is an error just like a hand-written standard module with the same name, and nothing is written (specifying overwrite replaces it; §14.9.3). A module whose corresponding file has no code and which has no boilerplate to add (§12.3) is left as is.
  * **Modules written by RAS v0.9 or earlier:** The managed region (`'--- RAS BEGIN ---` to `'--- RAS END ---`) is removed together with its contents, and then the rules above are applied (if code remains outside the region it is hand-written code; if not, it is a module without code).
* **Differential application:** A module whose content hash equals the current hash on the Excel side (computed and cached by the Bridge with `RtlComputeCrc32`) is skipped.
* **Atomicity:** When one sync updates multiple modules, the Bridge keeps the bodies from before the application and restores them if it fails midway.
* **Not applied while running or in break mode:** Rewriting code during macro execution or break mode causes a state reset or abnormal termination, so the Bridge defers application until Excel is idle and returns the status "pending".
* **Compile check after application (optional):** If `sync.compileCheck = true` in `ras.toml`, the Bridge runs the VBE's "Compile VBAProject"; if there are errors, it converts the locations to RAS-side positions with the source map and shows them in VS Code as diagnostics.
  * The compile command is looked up in the VBE **menu bar** with `FindControl(Id:=578)` (it is not necessarily on the "Debug" toolbar). A control that is disabled (`Enabled = False`) means "already compiled", not a failure.
  * A compile error appears as a modal dialog in the VBE, so run it under the dialog monitoring of §14.10.6. Before closing the dialog, read the module and line from the VBE selection (`ActiveCodePane.GetSelection`). Even if they cannot be read, the closing of the dialog and the classification of the result do not change.
* **Notification of state reset:** The status shows that rewriting the code resets the VBA state (global variables). `@init` (§12.3) reinitializes it at the next macro entry.

### 14.7 Excel → local direction (`--pull` / automatic)

* **RAS-managed modules:** One direction only (RAS → Excel). A `' RAS-GENERATED hash=<CRC32>` line is recorded at the top of the generated code. If it is edited in the VBE (hash mismatch), procedures and declarations added in the VBE are imported into the RAS files (§14.7.3), and other edits (rewriting or deleting generated code) are warned about as **drift**, letting the user choose among "overwrite with RAS", "show diff", and "save the VBE-side edits as `.vba.patch`". Generated code is not reverse-transpiled. Document modules (§12.2) are treated the same way: when a sheet module that RAS generated is edited in the VBE, added code is imported and everything else becomes drift.
* **Unmanaged modules (hand-written VBA, user forms):** Synchronized in both directions. They are saved in the `vba/` directory as `.bas` / `.cls` / `.frm` + `.frx`. The Bridge computes each module's CRC32 every 1 to 2 seconds and sends back only the changed ones through shared memory (the user form designer information `.frx` is binary, so it is `Export`ed through a temporary file only when a change is detected). It also syncs when the workbook is saved (`Application.WorkbookBeforeSave`).
* **Referencing unmanaged modules from RAS:** The public signatures of the VBA modules in `vba/` are analyzed so that they can be called from RAS with types (`import { Foo } from "vba:Module1";`).

> **Implementation note (current version):** Only the offline way of syncing unmanaged modules, which reads and writes the workbook file, is implemented (§14.7.5). Change detection by the Bridge and sending modules back in the live sync are not implemented. The `vba:` import is §14.7.6. By default (`[sync] pull-unmanaged = true`), every sync converts the workbook's hand-written VBA to RAS, imports it into the project and moves it under RAS management (§14.7.1). To keep hand-written VBA as it is in `vba/`, set `pull-unmanaged = false`.

#### 14.7.1 Importing hand-written VBA (moving to RAS management)

Live sync (`ras sync`, `ras watch`, the VS Code language server) and `ras pack` read the workbook's VBA project before writing, convert the hand-written code that RAS does not yet manage into RAS, and import it into the project. This feature moves an existing workbook as is into a RAS project, and can be disabled with `[sync] pull-unmanaged = false` in `ras.toml`.

| In the workbook | Imported into | Condition |
|---|---|---|
| Standard module `Module1` | `src/Module1.ras` | No `RAS-GENERATED` line, and it has code. The project has no module (file) with the same name |
| Hand-written code in the module of sheet `Sheet1` / `ThisWorkbook` | `objects/Sheet1.ras` / `objects/ThisWorkbook.ras` (§12.2) | No `RAS-GENERATED` line, and it has code (modules with only `Option` statements and comments are excluded). The corresponding file does not exist, or exists without code (a file left as created by §14.7.2 is replaced with the imported content) |
| User form `frmInput` created in the VBE | `forms/frmInput.form.json` and `forms/frmInput.ras` (same as §14.11.6) | No marker line (`' RAS-FORM`). `forms/` has no file with the same name |
| Class module `Equipment` | `export class Equipment` in `src/Equipment.ras` | No `RAS-GENERATED` line, and it has code. The project has no module (file) with the same name |

* **Class modules:** Module variables become fields (`Private` becomes `private`), procedures become methods, `Property` becomes accessors (§3.6), and `Class_Initialize` becomes `constructor()`. Unqualified references inside the class get `this.`. Constants and enums are placed before the class (at the top level of the file). Because the file name equals the class name, the name of that file's standard module becomes `Equipment_` (§12.1.1). Custom events (`Event` / `RaiseEvent`) become an `event` declaration and its invocations (§12.2.2). `Class_Terminate` and `Implements` are not supported (`// TODO(VBA):`).
* **What stays VBA:** What cannot be written in RAS (`Declare`, declarations and procedures enclosed in `#If … #End If`, procedures containing statements that cannot be converted, and procedures that do not compile even after conversion) is not left as `// TODO(VBA):` but imported as is, as a `vba` block (§14.7.4).
* **Conversion:** The same VBA → RAS conversion as `ras form pull` (§14.11.6) is used. In standard modules, `Public` (or omitted) procedures, variables, constants, and enums are `export`ed, and `Private` ones stay inside that module. For references among the modules being imported, unqualified calls become `import`s (`Total(1)` → `import { Total } from "src/Module1"`). Calls qualified with the module name (`Module1.Total(1)`) are used as is without an `import` (§12.1.2).
* **Sheets and `ThisWorkbook`:** Converted into the module's file (§12.2). They are not moved to standard modules, so calls to `Sheet1.Foo` from other modules and macro names registered on buttons (`Sheet1.Foo`) keep working as they are.
  * Event procedures (`Worksheet_Change`, `Workbook_Open`, etc.) become functions with `@on("Worksheet.Change")` / `@on("Workbook.Open")`.
  * `Me` becomes `this`. Members of the sheet (workbook) used without qualification (`Range("A1")`, `Cells(1, 1)`, `Name`) get `this.` (`this.range("A1")`; in VBA, `Range` inside a sheet module refers to that sheet).
  * `Public` procedures become `export function`.
  * Event procedures of ActiveX controls on a sheet (`CommandButton1_Click`) become functions with `@on("CommandButton1.Click")`, and references to the control (`Me.CommandButton1`, unqualified `CommandButton1`) become `this.CommandButton1` (§12.2.1).
  * `Private WithEvents app As Application` becomes the variable `let app: Excel.Application;`, and its event procedures (`app_SheetChange`) become functions with `@on("app.SheetChange")` (§12.2.2).
  * Things treated as not convertible (TODO): events that `@on` does not handle (`Workbook_SheetPivotTableUpdate`, etc.), and things that cannot be written in a document module file, such as `Public` variables and constants (`E0650` in §12.2).
* **Code written later in the VBE:** If code is written in the VBE in a sheet that had no RAS code (a sheet with no file, or with a file without code), it is imported at the next sync according to the rules above. Code added in the VBE to a module that has RAS-generated code is imported by §14.7.3.
* **Module names:** The VBA name of an imported module is determined by the file name (§12.1.1). A name containing `_` such as `mod_Util` becomes `ModUtil`, and the workbook's `mod_Util` is deleted when replaced. If a name collides with another module or sheet, it is not imported (a message is shown). The modules of sheets and `ThisWorkbook` are imported into a file named after the code name, without renaming (`Sheet_Data` → `objects/Sheet_Data.ras`).
* **Original VBA:** The code at the time of import is saved to `vba/<name>.bas` (`.cls` for sheets, `.frm` for forms) as UTF-8 with LF (excluding the RAS-managed region of v0.9 or earlier).
* **Form design:** Live sync reads the `.frm` / `.frx` written out with `VBComponent.Export` (including changes Excel has not saved). `ras pack` reads from the workbook file.

**Replacement:** The first line of an imported file gets the marker `// RAS-IMPORTED <name>`. Sync treats files with the marker as follows.

| Imported file | The workbook's hand-written code |
|---|---|
| Has no `// TODO(VBA):` line | Replaced with the code generated from that file (no overwrite option needed). Standard modules, forms, and sheet / `ThisWorkbook` modules are all replaced as a whole module |
| Has a `// TODO(VBA):` line | Left as is, not replaced. The module generated from that file is not written (for `ThisWorkbook`, the boilerplate to add (§12.3) is not written either). It is shown in the sync result as "not replaced" |

* If replacement happened with lines that could not be converted (§14.11.6) remaining, that processing would be lost from the workbook, so no replacement is made while `// TODO(VBA):` lines remain. Fix them and delete the `// TODO(VBA):` lines, and the next sync replaces the code.
* When replacement succeeds, the marker line is rewritten as a normal comment (`// ブックの VBA（<name>）から変換したファイルです。…` — "This file was converted from the workbook's VBA (<name>). …"). From then on it is treated as a normal RAS module. The number of lines does not change (so that the generated code with line numbers does not change).
* Imported files are included in the project build. If the conversion result has a compile error, sync does not happen, as with any other build error (the workbook does not change).
* If there is no marker and a project module and a hand-written workbook module collide on the same name, it is an error as before (specifying overwrite replaces it; §14.9.3).
* `ras pack` does not import when the workbook is open in Excel (when an owner file exists) or when `--output` is specified.

#### 14.7.2 Creating a file for each sheet

Sync (`ras sync`, `ras watch`, the VS Code language server) and `ras pack` create, for each worksheet of the workbook and for `ThisWorkbook`, the module's file `objects/<code name>.ras` (`objects/Sheet1.ras`) / `objects/ThisWorkbook.ras` (§12.2) if it does not exist. This runs after the import of §14.7.1. It can be disabled with `[sync] sheet-files = false` in `ras.toml`.

```typescript
// This is the module of the sheet "Sales" (code name Sheet1) (created during sync).
// The code written in this file becomes the module of sheet Sheet1 in the workbook (spec §12.2).
// Events are received by functions with @on("Worksheet.<event name>"). Example:
//
//   @on("Worksheet.Change")
//   function onChange(target: Excel.Range) {
//       // When a cell value changes. This sheet is represented by this: this.range("A1")
//   }
```

* The created file contains only comments, so the workbook's module does not change until you write code (a file without code in §12.2).
* **Duplicated sheets:** If the module of a sheet with no file has a `RAS-GENERATED` line, it is regarded as a sheet duplicated together with its code by duplication in Excel (right-click the tab → "Move or Copy", `Worksheet.Copy`), and instead of a comment-only file, **a copy of the source file** is created. The generated code is not converted back into RAS; the RAS file that generated the same code is copied.
  * **How the source is determined:** The module's code is compared with the code last written to each sheet (`build/sync/<code name>.vba`; if absent, the code generated from the current file), and the sheet that matches is the source. The comparison is the same as in §14.7.3 (differences in whitespace, letter case, and line numbers are ignored). Sheets whose `RAS-GENERATED` line has the same hash are checked first.
  * **Duplication:** `objects/<source code name>.ras` is copied as `objects/<target code name>.ras` without changing its content. The sheet itself is written as `this`, so the copied file works as the code of the target sheet. Places that write the source's code name (`Sheet1.range(...)`) are not rewritten (they continue to point to the source sheet).
  * **Code added in the VBE after duplication:** If something was added compared with the source's code, it is imported into the copied file by the rules of §14.7.3. If something from the source's code was rewritten or deleted, the file is copied and then the module is treated as drift (§14.7).
  * **Source unknown:** A module that matches no sheet's code (a sheet duplicated from another workbook, a sheet whose source file has been deleted, etc.) gets no file created, the module is left as is, and it is shown in the sync result.
  * With `sheet-files = false`, no duplication is done either. The module is left as is and shown in the result.
  * A sheet duplicated by a macro at run time does not go through sync, so it runs with the duplicated code as is (`this` points to that sheet). If you sync after saving that workbook, the file is created by the rules above.
* A file is not created in these cases: a file with the same name exists; or `objects/` has a file that corresponds to no sheet (it is regarded as a sheet whose code name was changed, so nothing is created, and the `E0610` message points out that the file name should be changed).
* Chart sheets are not covered.
* A file deleted while its sheet remains is re-created at the next sync (a comment-only file; generated code remaining in the module is removed by the rule of §14.6). If it is not wanted, set `sheet-files = false`. To delete a sheet itself, use `ras sheet remove` (§14.16).
* `ras pack` creates them by the same rules (not when the workbook is open in Excel or when `--output` is specified).

#### 14.7.3 Importing code added in the VBE

When a module that RAS generated (one with a `RAS-GENERATED` line) is edited in the VBE, sync compares the generated code with the current module and imports **what was added** into the RAS file. This is to bring edits such as adding a sheet event procedure in the VBE (choosing from the object and procedure lists) or appending a procedure to a standard module back into the RAS file.

* **Targets:** Standard modules, and the modules of sheets and `ThisWorkbook`. Class modules and forms (§14.11.7) are not covered. It runs in live sync and `ras pack` (same conditions as §14.7.1), and is disabled by `[sync] pull-unmanaged = false`.
* **What it is compared with:** The previously written code. Sync and `ras pack` save the code written to a module in `build/sync/<module name>.vba`. If it does not exist (synced on another PC, `build/` was deleted), the comparison is with the code generated from the current source.
* **How it is compared:** The module is divided into the statements of the declaration section (before the first procedure) and procedures (`Sub` / `Function` / `Property`, including the comment right before). The VBE keeps code in a formatted form, so differences in whitespace and letter case and the presence of line numbers (for `Erl`) are ignored.

  | What is in the current module | Treatment |
  |---|---|
  | A procedure whose name is not in the previous code | **Added.** Converted to RAS and imported |
  | A declaration-section statement not in the previous code (variable, constant, `Declare`, etc.) | **Added.** Converted to RAS and imported |
  | A procedure or declaration identical to the previous code | Stays as generated |
  | A procedure with the same name as in the previous code but different contents, or a procedure or declaration that has disappeared | **Drift.** Not imported (the warning and choices of §14.7) |

* **Import:** The added items are converted to RAS by the same conversion as §14.7.1 and appended to the end of that module's file with the comment `// VBE で追加されたコードを取り込みました（<hash>）: <name>` ("Imported code added in the VBE (<hash>): <name>"). The hash is of the added code and serves as a marker to avoid appending the same thing twice (the same comparison is made at every sync, even while a `// TODO(VBA):` remains and is waiting for replacement). The original added VBA is saved to `vba/<name>.bas` (`.cls` for sheets).
  * An event procedure added to the module of a sheet or `ThisWorkbook` becomes an `@on` handler (`Worksheet_Activate` → `@on("Worksheet.Activate")`, `CommandButton2_Click` → `@on("CommandButton2.Click")`). If that file already has a handler for the same event, this counts as a "procedure with the same name but different contents" (drift), because two procedures with the same name cannot be written in the VBE.
  * While the appended code has a `// TODO(VBA):` line, as in §14.7.1, nothing is written to that module (the workbook's code is kept).
  * If the appended file gets a compile error (it collides with a name in the file, it calls a hand-written procedure that is not in the project, etc.), the file is restored to its content before the append and treated as drift.
* **Writing:** The module is rewritten with the code generated from the file after the import (no overwrite option needed). For a module in which drift remains, only the added items are imported and nothing is written to the module (it waits for the drift choice; choosing "overwrite with RAS" rewrites it with the code generated from the file after the import).
* The sync result shows the names of the imported procedures and the files they were appended to.

#### 14.7.4 Blocks written as VBA (`vba`), and type-based rewriting in import

**`vba` blocks:** Writing `` vba`…` `` at the top level of a file outputs the VBA inside the backticks as is into that file's module. It is for keeping, inside the project, VBA that cannot be written in RAS (`As Any` in `Declare`, conditional compilation, a backward `GoTo`, etc.).

```typescript
// src/Util.ras
vba`
Private Declare PtrSafe Function SafeArrayAllocDescriptor Lib "oleaut32" ( _
        ByVal cDims As Long, ByRef ppsaOut() As Any) As Long
`;

vba`
Public Function EmptyLongArray() As Long()
    If SafeArrayAllocDescriptor(1, EmptyLongArray) <> 0 Then Err.Raise 5
End Function
`;
export declare function EmptyLongArray(): any;

export function demo(): int {
    return uBound(EmptyLongArray());   // -1
}
```

* **Where it can be written:** At the top level of modules in `src/`, files in `objects/`, and form code-behind. It cannot be written in type definition files (`.d.ras`) or inside a class.
* **Contents:** Output exactly as written. Escapes (`\n`) and `${…}` are not interpreted. `` ` `` cannot be written. Line numbers (for `Erl`) are not added.
* **Output position:** Declarations (`Declare`, variables, constants, declarations enclosed in `#If`) are output in the declaration section of the module, and procedures (`Sub` / `Function` / `Property`) after the procedures generated in that module. A block that has both is split before the line of its first procedure (or the `#If` that encloses it, and the comment lines right above it), since VBA does not allow a `Declare` after a procedure.
* **Calling from RAS:** Procedures inside a block are not visible to RAS. To call one, write `declare function name(arguments): return type;` in the same file (`void` for a `Sub`; add `export` if other modules also use it). The declared name is output as is (even if it has the same name as a VBA function such as `Trim`, no `_` is added). A name declared with `export declare function` in a sheet or form file becomes a member of that sheet or form, just like `export function` (`Foo(...)` / `this.Foo(...)` from inside the file, `Sheet1.Foo(...)` from other modules). When you write an event procedure (`Worksheet_Change`, etc.) in a block, do not write a declaration (Excel calls it). `Workbook_Open` of `ThisWorkbook` cannot be written in a block because the compiler generates it (§12.3) (to keep it as VBA in an import, rename it to `Workbook_Open_VBA`, place it in a block, and call it from an `@on("Workbook.Open")` handler).
* **When calling RAS code from inside a block:** Use the generated VBA names. An enum member is `Enum_Member` (`Level_lvHigh`), and a function or variable with the same name as a VBA function gets a trailing `_` (`Trim_`).
* **Module visibility:** A module with a `vba` block does not get `Option Private Module`.
* **Running without Excel (`ras run` / `ras test`):** Blocks are not executed. Calling a declared function causes a run-time error.

**Handling in import (§14.7.1):** After conversion (VBA → RAS), import finishes in the following order.

1. **Type-based rewriting:** Among the things VBA does implicitly, those that cannot be decided without knowing types are rewritten from the result of type-checking the imported files as a project. Rewrites are limited to those that give the same result as VBA.

   | Converted RAS | Type | Rewrite |
   |---|---|---|
   | `if (n)`, `while (n)` | number, enum | `n != 0` |
   | `!n` | integer | `~n` (VBA's `Not` is a bitwise operation) |
   | `a && b`, `a \|\| b` | integer (one side may be `any`) | `a & b`, `a \| b` |
   | A `Range` used as a value (comparison, assignment, embedding in a string, condition) | `Excel.Range` | Add `.value` (default member) |
   | `f(…) = v` (the function returns a `Range`) | `Excel.Range` | `f(…).value = v` |
   | Assignment among numbers, strings, dates, and booleans | — | `cStr(x)`, `cLng(x)`, `x as int`, etc. Boolean → number is `(x ? -1 : 0)`, number → boolean is `x != 0` |
   | Comparison of a number with a string, date or boolean | — | `cDbl(x)` for a string or a date (a date is compared as its number of days: `d > 0` says a date was set), `-1` / `0` for `true` / `false` |
   | A boolean embedded in a string (joined with `&`) | `boolean` | `cStr(x)` (VBA's `&` gives `True` / `False`, a template literal `true` / `false`) |
   | A named argument in another case (`fileName:` for `filename`) | — | spelled as the parameter is (VBA's named arguments are named whatever their case) |
   | `letValue(x)` (the right side of an assignment without `Set`) | `x.value` for `Range`, `x` for numbers, strings, etc. | Where the type is unknown (`any`, `object`), it remains `letValue(x)` |

   The mechanical fixes of `ras check --fix` (spelling of Excel / VBA members, etc.) are also applied at the same time.
2. **Procedures that do not compile:** A procedure in which errors remain after step 1 is replaced, for that procedure only, with a `vba` block (and a `declare function`), and imported again. A procedure whose original VBA is wrong (VBA does not compile until use, so errors in unused procedures tend to remain) is also kept as is this way. Within a block, project names (enum members, names like `Trim_`) are rewritten to the generated VBA names. Class methods and `Property` cannot be made `vba` blocks, so they remain as errors.
3. The sync result shows the names of the procedures left as VBA.

Other things kept as VBA at the conversion stage (`vba` blocks) are: `Declare`; ranges of conditional compilation; procedures containing statements that cannot be converted (error handling with `Resume` / `Resume Next`, a `GoTo` into a block, `GoSub`, etc.); arrays with a specified size at module level (`Private a(1 To 8) As String`); a `Type` with an array field whose size is not a number (one whose size is a number has an `@bounds` field, §2.5.1); and `Type`s in sheets, `ThisWorkbook`, and forms (`struct` cannot be written in those files). Procedures that use them are also kept as VBA, and the argument types of the `declare function` are `any`. Other `Type`s become `struct`.

Separately from import, a function in a sheet or `ThisWorkbook` file whose name equals a hidden member of `Worksheet` / `Workbook` (the Excel 5 events `OnSheetActivate`, `OnDoubleClick`, `OnEntry`, `OnCalculate`, etc., and drawing-object collections such as `Buttons`) is output in VBA with a trailing `_` (as is, it would not compile, with "This member identifier already exists in the object module").

**Built-ins used by import:**

| Name | Meaning | VBA |
|---|---|---|
| `letValue(x)` | The value that VBA's `v = x` (without `Set`) stores. If `x` is an object, the value of its default member (`v = ws.Range("A1")` is the cell value); otherwise `x` | `RAS_LetValue(x)` |
| `dynamicArray()` | The array with no elements yet that `Dim a()` declares (`isArray` is true, and `uBound` is run-time error 9 until `redim`). Used as the initial value of an `any` variable (§4.6) | `RAS_DynamicArray()` |
| `isAllocated(a)` | Whether the array has space to hold elements (false for an array still at `dynamicArray()` and after `erase`). `Not Not a` (an array variable) in VBA code becomes this, and `Not a` becomes `(isAllocated(a) ? 1 : -1)` | `RAS_IsAllocated(a)` |

VBA arrays are handled with their declared lower bound, so import makes them `any` (§4.6) (`Dim a() As String` → `let a: any = dynamicArray();`, `ReDim a(1 To n)` → `redim(a, 1, n);`, `a(i, j)` → `a[i, j]`).

#### 14.7.5 Writing `vba/` back and `ras sync --pull`

A project with `[sync] pull-unmanaged = false` does not take hand-written VBA into RAS; it keeps it as files in `vba/`.

* **Writing back (`ras pack`):** The `.bas` (standard modules) and `.cls` (class modules) files of `vba/` are written as the workbook's modules of the same name (case is ignored; a module the workbook has keeps its spelling). Modules RAS generates (with the name of a file of `src/`, taken over, recorded in `build/sync/`, or with a `RAS-GENERATED` line) and modules that are a sheet's, `ThisWorkbook`'s or a form's in the workbook are not written. `.frm` files have no `.frx` (designer), so they are not written, with a warning. The module of a file deleted from `vba/` is not deleted from the workbook.
  * **What is written:** The file from its `Attribute VB_Name` line on, with CRLF. The VBE's export format (a `.cls` with `VERSION` and `BEGIN … END`) is read too. A file without an `Attribute VB_Name` line gets one, and a class gets the `Attribute` lines of a class added in the VBE (`VB_PredeclaredId = False` and so on).
* **Taking in (`ras sync --pull`):** Reads the workbook file and writes its unmanaged modules into `vba/` as `ras unpack` does (drift of RAS-managed modules goes to `build/drift/`). When the workbook is open in Excel, a warning says that its saved contents are read (changes not saved are not included).
* **Which side changed:** At every extraction, pull and write, the module's contents (LF, without trailing blank lines) are recorded in `build/unmanaged/<module>.vba` (the base); the next sync compares the file and the workbook each with the base.
  | Changed | `ras pack` | `ras sync --pull` |
  |---|---|---|
  | The file only | Written | The file is kept, with a note that `ras pack` writes it |
  | The workbook only | Not written; a warning points to `ras sync --pull` | The file is replaced |
  | Both (also: no base and different contents) | Error (`--overwrite` writes the file) | Error (`--overwrite` takes the workbook's) |
* `ras unpack` still replaces the files without comparing (it records the bases). Only standard and class modules have bases; the modules of sheets and forms are always replaced by the workbook's on `--pull` too.

#### 14.7.6 `vba:` imports

`import { Tax, RATE } from "vba:Legacy";` (also `import * as L from "vba:Legacy";`) imports the public names of `vba/Legacy.bas`, with types.

* **What:** Standard modules (`.bas`) of `vba/`. Case is ignored in the module name. Without the file: `E0120`. Only modules that some file names with `"vba:…"` are read.
* **Names:** `Sub`s / `Function`s that are not `Private` (`declare function`), `Public` / `Global` constants (`declare const`; with the value when it is a number, string or boolean literal) and variables (`declare let`; they can be assigned), and `Public Enum`s (whose values are number literals or omitted). `Property` procedures, `Type`s, `Declare`s and `Private` names are not imported. No `export` is needed (every name that can be imported is public).
* **Types:** As the conversion of §14.7.1 (`Long` → `int`, `Integer` → `short`, `Range` → `Excel.Range`, no type → `any`, classes outside the project → `object`). A `Variant` parameter that is not `ByVal` is `byref`, `Optional` is optional, `ParamArray` is `...rest: any[]`. A name that is a RAS keyword gets a `_` (the VBA keeps the original name).
* **Output:** Called through the module (`Legacy.Tax(100&)`, `Legacy.RATE`): another module's procedure of the same name is not called by mistake.
* **Not global:** Unlike the declarations of `types/*.d.ras`, they are usable only in the files that import them.
* **Debug run (§14.10):** Procedures run in Excel like other hand-written VBA (`W0511` without Excel; `mockRun("Legacy.Tax", …)` in tests). Constants are their literal values; variables have values of the debug run only (starting from the zero of their type).
* In a project with `pull-unmanaged = true` (the default), the workbook's hand-written modules are taken into RAS on every sync (§14.7.1), so use `vba:` imports with `pull-unmanaged = false`.

### 14.8 Source maps and debugging

* The correspondence between each statement of the generated VBA and the RAS source position is saved in `build/*.rasmap`.
* With the `--erl` option (default for debug builds), line numbers are added to the generated VBA, and the RAS source position is restored and shown from the `Erl` of a run-time error.
* In the VS Code extension's "Show generated VBA", the VBA line corresponding to the cursor position is highlighted.
* Debugging with breakpoints is done on the JavaScript runtime, not in VBA (§14.10). The `debugger;` statement (§14.10.9) that stops inside the source also outputs nothing in a VBA build.

### 14.9 Offline writing (Excel not running)

Without starting Excel, ras reads and writes the VBA project inside the workbook file directly. It is supported from the first release. It is used for builds and generating deliverables in CI, for working in environments without Excel, and for reflecting changes while the workbook is closed.

#### 14.9.1 Target files

| Format | Support |
|---|---|
| `.xlsm` / `.xltm` / `.xlam` | Supported (`xl/vbaProject.bin` inside the OPC zip) |
| `.xlsb` | Supported (same) |
| `.xlsx` | Converted to `.xlsm` and output at `ras pack` time (`--convert`). The original file is not rewritten |
| `.xls` (BIFF8) | Not supported |

#### 14.9.2 File structure and write procedure

`vbaProject.bin` is a compound file (CFB), and the following are rewritten according to [MS-OVBA].

1. **`VBA/<module>` stream:** The module source is encoded in the target's code page (§13.7) and stored in the MS-OVBA compression format. P-code (the performance cache) is not written, and the stream contains only the source (`MODULEOFFSET = 0`).
2. **`VBA/_VBA_PROJECT` stream:** Replaced with the minimal form that indicates no performance cache (7-byte header, Version = `0xFFFF`). As a result, Office recompiles from the source on the next open, and no P-code inconsistency occurs even between Office versions with different build numbers (including 32-bit / 64-bit).
3. **`VBA/dir` stream (compressed):** `PROJECTCODEPAGE` and the module records (name, Unicode name, stream name, kind, `MODULEOFFSET`, `MODULEPRIVATE`, etc.) are regenerated to match additions, deletions, and renames.
4. **`PROJECT` stream:** The `Module=` / `Class=` / `Document=` / `BaseClass=` lines and the `[Workspace]` section are regenerated. Existing values such as `ID`, `CMG` / `DPB` / `GC` (protection information), and `HelpFile` are preserved.
5. **`PROJECTwm` stream:** The MBCS / Unicode name mapping table of the module names is regenerated.
6. **Class attributes:** `Attribute` lines such as `VB_PredeclaredId` are stored at the beginning of the source (the constraint that required `Import` in live sync does not exist offline).
7. **Document modules:** `ThisWorkbook` and sheet modules are rewritten only if they correspond to `workbookPr/@codeName` in `xl/workbook.xml` and `sheetPr/@codeName` of each sheet. The whole module source is replaced with code generated from the corresponding file (§12.2) (the leading `Attribute` lines are left as they were. Handling of modules with hand-written code remaining, etc., is the same as §14.6). `ras pack` and sync do not create or delete sheets (adding, duplicating, and deleting sheets is `ras sheet`; §14.16). If the workbook has no sheet corresponding to a file in `objects/`, it is an error (`E0610`; §12.2).
8. **User forms and other storages:** Unmanaged standard and class modules are written from `vba/` when `pull-unmanaged = false` (§14.7.5). Unmanaged forms (designer storage) are not rewritten (rebuilding them from `.frm` / `.frx` in `vba/` is not implemented). For forms in `forms/`, the designer storage is generated from the FormSpec and written (§14.11). Storages with no changes are preserved byte for byte.
9. **OPC package:** The `vbaProject.bin` part, relationships, and `[Content_Types].xml` (`application/vnd.ms-office.vbaProject`, with the workbook's main content type changed to the macro-enabled version) are made consistent. Other parts are copied as zip entries without recompression.

#### 14.9.3 Safety

* **Atomic writing:** Written to a temporary file in the same directory and swapped in after verification (described below). The file from before the replacement is kept in `build/backup/` (the number of generations is specified in `ras.toml`).
* **Lock detection:** If the target workbook is open in Excel (the file is locked, or it exists in the ROT), offline writing is not performed and it switches to live sync (§14.1 to 14.8). There is no `--force-offline`.
* **Verification after writing:** The written `vbaProject.bin` is read again by ras itself, and it is confirmed that the sources of all modules match.
* **Digital signature:** If the VBA project is signed, rewriting invalidates the signature. ras shows a warning and then deletes the signature part (`vbaProjectSignature*.bin`). If a signing certificate is specified with `pack.sign` in `ras.toml`, it re-signs.
* **Password-protected projects:** If the project is protected (`DPB`), both writing and reading are errors.
* **Leftover owner files:** Lock detection also looks for the owner file (`~$Book.xlsm`). If Excel terminates abnormally, this file remains and the workbook keeps being judged "open" even though it is not, so the error message points out the file to delete.
* **Never silently replace hand-written modules:** If the workbook has a standard module, class, or form with the same name that RAS did not generate (it has no `RAS-GENERATED` line), or if the module of a sheet or `ThisWorkbook` whose file has code contains hand-written code (§14.6), it is an error and nothing is written (name comparison is case-insensitive). `--overwrite` allows the replacement.
* **Detect in advance compile errors that only the VBE would find:** Offline writing does not compile, so kinds of mistakes that would only be found in a VBE dialog after opening the workbook are checked before writing.
* **`Option` statements of document modules:** Because the whole module is generated, `Option Explicit` / `Option Compare Binary` are output at the beginning, as with other modules (§12.2).

#### 14.9.4 Offline reading (`ras unpack`)

* The source part of the `VBA/<module>` stream is decompressed and extracted, converted from the code page to UTF-8. Unmanaged modules and forms go to `vba/`, and RAS-managed modules are used only for drift detection (the same `RAS-GENERATED hash` as §14.7).
* If a file in a "VBA stomping" state, where the source part does not match the P-code, is detected, a warning is shown (the source side is taken as authoritative).
* The contents of the standard and class modules taken out are recorded in `build/unmanaged/`, as the base from which writing back and `ras sync --pull` tell which side changed (§14.7.5).
* Files in `vba/` are saved as UTF-8 with LF (to make diffs easy). This is not the VBE export format (ANSI code page, CRLF), so they cannot be used with the VBE's "Import File".

#### 14.9.5 Writing through Excel (`ras pack --via-excel`)

On Windows, writes through Excel's object model: to leave saving the workbook to Excel itself (when Excel does not accept a file the offline write made, for example).

* **Start:** A new Excel is started without showing it (an `Excel.Application` is created), with `DisplayAlerts` and `EnableEvents` off and `AutomationSecurity` set to `msoAutomationSecurityForceDisable` (macros such as `Workbook_Open` do not run), and the workbook is opened without updating links.
* **Writing:** The same as the live sync (§14.6, §14.7.1, §14.7.2): the hand-written VBA is taken over, and the modules and user forms are written. The prerequisite is the same too ("Trust access to the VBA project object model").
* **Saving:** Once written, the workbook is saved (with `--output`, `SaveCopyAs` writes that file and the workbook is not changed), closed, and Excel quits. When nothing was written (a compile error, for example), it is not saved. `ribbon.xml` (§12.5) is written into the saved file by the offline write.
* **Limits:** An error when the workbook is open in Excel (use `ras sync`). It cannot be used with `--convert`. `vba/` is not written back (§14.7.5). An error on platforms other than Windows.

#### 14.9.6 `ras setup`

* For each version of Excel of the current user (those with `HKEY_CURRENT_USER\Software\Microsoft\Office\<version>\Excel`), shows the "Trust access to the VBA project object model" setting (the DWORD value `AccessVBOM` in `…\Excel\Security`) and turns on those that are off.
* Before changing anything, it shows the registry values it changes and what that means (programs this user runs can read and write the VBA of workbooks), and asks (`--yes` does not ask; without a terminal and without `--yes`, nothing is changed).
* `--check` only shows (exit code 0 when one is on). `--disable` turns it off again.
* When a group policy (`Software\Policies\Microsoft\Office\<version>\Excel\Security`, of the user or of the machine) decides the value, a warning says that the user's setting has no effect.
* An Excel that is running takes the new setting when it is restarted. RASBridge is not used (the implementation note of §14.2), so it is not installed. An error on platforms other than Windows.

#### 14.9.7 Embedding the sources for RAS on web (`ras pack --web`)

`ras pack --web` (or `[pack] web = true` in `ras.toml`) embeds the RAS sources other than the tests in the workbook, in the same write that writes the VBA. RAS on web (§14.10.11) compiles these sources in the browser and runs the macros. Nothing changes in Excel (the embedding is data Excel does not show, and affects neither the VBA nor the sheets).

* **Where:** a custom XML part (`customXml/item<N>.xml`; `Workbook.CustomXMLParts` in Excel). Excel renumbers the parts when it saves, so the part is found by the namespace of its root element, `urn:ras:web`, not by its file name. The parts that go with it (`customXml/itemProps<N>.xml`, its relationships, the `customXml` relationship in `xl/_rels/workbook.xml.rels`, `[Content_Types].xml`) are written and removed with it.
* **Form:**

  ```xml
  <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
  <ras:web xmlns:ras="urn:ras:web" format="1" ras="0.3.0" sha256="…"><ras:data>UEsDBBQAAAAI…</ras:data></ras:web>
  ```

  `ras:data` is a zip of the files in base64 (so that how Excel treats spaces and line breaks when it writes the part again does not matter; white space is ignored when it is read). `sha256` is the hash of the zip: an embedding that does not match it is damaged and not used. `format` is the version of the form of the embedding (1 now; a newer one is not read), `ras` the version of `ras` that wrote it.
* **What goes in:** the `.ras` files of `src/`, `objects/` and `types/` (the files of `[[shared]]`: those inside the project where they are, those outside it as `src/<name>.ras`), the files of `forms/` (designs, code-behind, pictures), `ras.toml` rewritten (only `[project]`, `[target]`, `[build]`, `[doevents]`, `[lint]` and `[init]` are kept, without `project.workbook`), and `manifest.json`. `test/`, `vba/`, `ribbon.xml` (it is in the workbook's `customUI`) and `build/` do not. The sources go in as they are, comments included.
* **`manifest.json`:** `format`, `ras`, `project` (the project's name), `codepage`, `files` (the list of the files) and `modules` (the name of each module of the VBA that holds generated code in the workbook after the write, with the value of its first line `' RAS-GENERATED hash=`: those the same write wrote, and the document modules left as they were because their generated code was the same).
* **Freshness:** the embedding and the VBA can change apart (fixed in the VBE, written without the web mode). When the workbook is opened, `modules` is compared with its VBA, and these are told: modules whose first line has another hash, or that RAS generated without a record (from another write); modules whose hash matches but whose body changed (drift, §14.7); modules recorded that the workbook does not have; modules with code and no `RAS-GENERATED` (hand-written VBA, which does not run on the web). The code of a form has no `RAS-GENERATED` line, so the forms whose `forms/<name>.form.json` is in `files` and the form of the dialogs, `RAS_Dialog` (§14.11.15), are not hand-written.
* **Writing:** a `ras pack` without `--web`, and without `[pack] web = true`, removes the embedding when the workbook has one (no sources older than the VBA are left). `--no-web` overrides `[pack] web = true`. When the embedding is written, an error of the build to JavaScript (`--target js`) is an error and nothing is written, and the warnings of `ras check --target stand-in` (§14.10.8) are shown. An embedding larger than 5 MB is warned about. The result says whether it was written or removed.
* **Other ways in:** `ras pack --via-excel` embeds it by an offline write into the file Excel saved. `ras sync` writes and removes the same content through `Workbook.CustomXMLParts`. The playground embeds it with “Download as .xlsm for RAS on web” in the ▼ of “Download as .xlsm”.
* **Extracting (`ras unpack --web [--out <folder>]`):** the embedding is extracted as a project folder (by default `<workbook name>/` in the workbook's folder; when files of the same names are there, nothing is written and it is an error). `workbook` of `ras.toml` is set to the workbook (a path relative to the folder extracted into; a full path when it is on another drive). For getting lost sources back, and for looking at what is in a workbook.

---

### 14.10 Debug execution (JavaScript runtime)

An execution path separate from VBA, for setting breakpoints, stepping, and inspecting variables in VS Code. It converts RAS source to JavaScript and runs it on Node.js, performing only the Excel operations through COM against a real Excel. In environments without Excel (macOS, Linux, Windows without Excel installed), it runs against a stand-in that loads the project's workbook (§14.10.8).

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
| `ras-excel.js` | The Excel stand-in (objects such as `Application`, `Workbook`, `Worksheet`, and `Range`, plus workbook and sheet events). Used when Excel is unavailable. §14.10.8 |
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

* **Calls initiated by Excel:** `@on` event handlers (workbook, sheet, controls on a sheet, `WithEvents` variables), `@udf`, ribbon callbacks, and the path that calls a RAS function from hand-written VBA cannot be started (calling hand-written VBA from RAS is possible via `Application.Run`). Events raised by Excel also cannot be received by RAS handlers. In debug execution without Excel (§14.10.8), the runtime raises the workbook and sheet events caused by the program's operations and calls the `@on` handlers. User forms are displayed and run in VS Code, not in Excel (§14.10.7). The events of what the user does can be raised with `ras run --event` (§14.13) and `simulate` in tests (§14.12.4), and functions with parameters and `@udf` functions can be called with `ras run --arg`; in debug execution without Excel, `@udf` functions are also called from the formulas of the cells (§14.10.8).
* **`typeof` for numbers:** JavaScript numbers do not distinguish `Long` from `Double`. `typeof` returns the type name when the static type contains only one numeric type (such as `double` or `string | double`); otherwise it returns `"Long"` for integers and `"Double"` for everything else. So narrowing a union type that contains several numeric types, such as `int | double`, with `typeof` can give a different result from the VBA build.
* **A string and `byte[]`:** assigned to each other as in VBA (the UTF-16 bytes of the string, from 0). `cStr` of an error value is `エラー 2042`, as in Japanese Excel (a template literal gives `Error 2042`).
* **`typeName`, `varType` and `isObject`:** when the static type of the argument is one numeric type, `string`, `boolean` or `date`, they give its name and number as VBA does (a `double` variable holding 1 is `"Double"` and 5, a `short` `"Integer"` and 2). `isObject` of a value of an object type is true.
* **Numeric type precision:** `long`, `currency`, and `decimal` are represented as double-precision floating-point numbers (`long` becomes inexact above 2^53, and `0.1m + 0.2m == 0.3m` does not hold for `decimal`). `float` is computed in double precision.
* **Hints (`I0520`):** The places where these differences may change the result from VBA are shown as hints of the language server and by `ras check --target stand-in`: a date made text without a format (`cStr(d)`, `format(d)`, `${d}` in a template literal), `typeof` of a union of several numeric types, `long` multiplication and powers, and `==` / `!=` of `currency` / `decimal`. The VBA itself is right, so they are not warnings.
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

#### 14.10.7 User forms

A form's code-behind (§14.11.2) is also a target of debug execution. The debug execution process cannot receive Excel's form events, so the form is not displayed in Excel but **in a VS Code panel**. The code-behind runs as JavaScript like other modules, and breakpoints, stepping, and variable inspection are available. Excel operations (reading and writing cells and so on) are still performed against the real Excel.

* **Starting:** Start by displaying the form from the "Debug" CodeLens at the top of the form's code-behind, the button in the designer's title bar, or `<form name>.show` in the list of runnable functions. It can also be displayed from a function in another module with `frmInput.show()`.
* **Instances:** The instance is created when the form name (the default instance) is first referenced; the module variables are initialized and `Initialize` is raised. Referencing it after `unload` creates a new instance (the same as VBA). Each instance created with `new <form name>(...)` (§14.11.9) has its own module variables. The code-behind's JavaScript has only one set of module variables, so each time the runtime calls an event handler, a published function, or a handler attached with `on`, it swaps in that instance's values for the call and restores the originals afterward.
* **Display:** `show()` displays modally (the default for the generated form's `ShowModal`), and `show(vbModeless)` displays modelessly. Modal display does not return until the form is closed (`hide` / `unload`). Modeless display returns immediately, and even after the function that started it finishes, the process does not end until all displayed forms are closed.
* **Connection to the host:** For each debug execution, the VS Code extension listens on a TCP port on `127.0.0.1` and passes the port number to the process in the environment variable `RAS_FORM_HOST`. The runtime connects when it first displays a form. The generated code runs synchronously, so while waiting for user operations a worker thread handles the socket and the main thread waits at short intervals with `Atomics.wait` (the debugger's pause still works meanwhile). Communication is one JSON per line: the runtime sends the form's state (`show` / `update` / `hide` / `unload`), and the extension returns user operations (focus moves, input, clicks, selection, tab switches, and the close button). If `RAS_FORM_HOST` is absent (run outside VS Code), displaying a form is error 429.
  * In the playground (`web/`), the page is the host. The Web Worker that runs the program sends the form's state to the page, and the page draws the form over the page in the same form panel as the VS Code extension. User operations are returned to the worker through a `SharedArrayBuffer` (the worker waits with `Atomics.wait`). It is passed to the runtime as `hooks.formHost` (`send` / `receive`) instead of a socket. In a browser where the page is not cross-origin isolated (`SharedArrayBuffer` is unavailable), displaying a form is error 429.
* **The runtime holds the state:** The runtime holds control values, focus, and visibility, and the panel only draws them. Typed characters are passed to the runtime and then `Change` is raised, and the values rewritten by the handler are returned to the panel. Characters typed in succession while a handler is running (including while stopped at a breakpoint) are not lost (the panel does not overwrite an input field with an older value until the runtime has processed the last input).
* **Events:** The following events are raised in the same order as VBA. The handler calling conventions (declaration order, ignoring re-entry, `byref` arguments) are the same as §14.11.2.

| Trigger | Events |
|---|---|
| Creating an instance | `UserForm.Initialize` (after module variables are initialized) |
| Display | `UserForm.Activate`, then `Enter` of the first control in tab order |
| Focus move (click, Tab key, `setFocus()`) | `BeforeUpdate` (if the value changed), `AfterUpdate`, and `Exit` of the control being left, then `Enter` of the control moved to. If `cancel` in `BeforeUpdate` / `Exit` cancels it, the focus does not move, and that click or input does not take place either |
| Input (`TextBox` / `ComboBox`) | `Change` (per character) |
| Click | `Click` of a `CommandButton` and the like. A `CheckBox` / `OptionButton` / `ToggleButton` changes its value and raises `Change` and `Click` (an `OptionButton` in the same group becomes `false` and raises `Change`). A `CheckBox` / `ToggleButton` with `tripleState` set to `true` changes in the order `false` → `null` → `true` → `false`, as in Excel (`tripleState` has no effect on an `OptionButton`) |
| List selection (`ComboBox` / `ListBox`) | `Change`, `Click` |
| `SpinButton` arrows | Moves the value by `smallChange` and raises `Change`, `SpinUp` / `SpinDown` |
| `ScrollBar` / `MultiPage` / `TabStrip` operations | `Change` |
| Double-click | `DblClick` |
| Pressing and releasing a key | `KeyDown` of the control that has the focus (the form without one), `KeyPress` for a key that types a character (including Enter, Backspace, Esc, and Ctrl+letter), the input (`Change`), `KeyUp`. Setting `keyCode.value` to 0 in `KeyDown` cancels its `KeyPress` and input, and setting `keyAscii.value` to 0 in `KeyPress` cancels its input (the text is put back). Setting `keyAscii.value` to another character types that character. Keys of the IME's conversion raise nothing |
| Pressing and releasing a mouse button | `MouseDown` and `MouseUp` of the control (the form outside the controls) (`button` 1 left, 2 right, 4 middle, `shift`, the position from the control's top left in points). A click then raises `Click` |
| Enter / Esc key | `Click` of the `CommandButton` whose `default` / `cancel` is `true` |
| Close button (the panel's ✕, closing the panel's tab) | `UserForm.QueryClose` (`closeMode` = `vbFormControlMenu`). If `cancel` is set to a nonzero value, it does not close (if the tab was closed, the panel is reopened). On closing, `UserForm.Terminate` |
| `unload(this)` | `UserForm.QueryClose` (`closeMode` = `vbFormCode`), `UserForm.Terminate` |

  Handlers attached to a control with `on` (§12.2.3) are called after that control's `@on` handlers, in the order they were attached (except for `Enter` / `Exit` / `BeforeUpdate` / `AfterUpdate` raised by the form). They are detached when the form is closed.

  `Change` and the like are also raised when properties are changed in code, as in VBA (changes to `text`, `value`, and `listIndex`). `MouseMove`, drag and drop, and `Deactivate` are not raised. The panel does what a key does by default (moving the caret, selecting in a list and so on) itself, so setting `keyCode.value` to 0 cancels only the text it types.
* **Errors:** An error not caught by a handler does not stop execution, as with the VBA build's RAS error dialog (`RAS_EventError`). The error and the RAS location are shown in the debug console and the form's panel, and it waits for the next operation. To stop on an error, enable "Caught Exceptions" in VS Code's breakpoints.
* **MSForms objects:** The main properties and methods of the form (`caption`, `width` / `height`, `backColor`, `font`, `controls`, `activeControl`, `show` / `hide`) and of the built-in controls (§14.11.1) are implemented in JavaScript (`text` / `value`, `caption`, `enabled` / `visible` / `locked`, position and size, color and font, `ComboBox` / `ListBox` `addItem` / `removeItem` / `clear` / `list` / `column` / `listIndex` / `listCount` / `selected` / `multiSelect`, `MultiPage` `pages` / `selectedItem`, `TabStrip` `tabs`, `picture` / `mouseIcon` of `Image` and the like, and `loadPicture`). Initial values are read from `.form.json` (including `list` / `selectedIndex`). An unimplemented member is error 438, and an unsupported operation such as `controls.add` is error 445.
* **Appearance:** The panel draws the form with Windows' default colors (system colors) and fonts. Coordinates and sizes are in points, and the layout is roughly the same as an Excel form, but control rendering (border shapes, list row heights, the `ComboBox` drop-down, and so on) is the browser's and does not match Excel.
* **What is not reproduced:** Modality between Excel and VS Code (while a modal form is displayed, other parts of Excel and VS Code can still be operated; other forms of the debug execution cannot), `StartUpPosition`, user resizing of the form, and custom controls. A form's `zoom` is shown as scaling of the controls, and `scrollBars` / `keepScrollBarsVisible` / `scrollWidth` / `scrollHeight` / `scrollLeft` / `scrollTop` as scrolling within the panel.
* **Linking with cells:** A `ComboBox` / `ListBox` with `rowSource` reads its items from that cell range in Excel when the form is loaded. A control with `controlSource` shows that cell's value when the form is loaded (before `Initialize`), and writes the value changed by the user to the cell when it is committed (after `BeforeUpdate`, before `AfterUpdate`). If reading or writing fails, it is shown in the debug console and execution continues.

#### 14.10.8 Debug execution without Excel (Excel stand-in)

So that programs that operate Excel can be debugged even in environments where Excel cannot be driven through COM. In place of Excel, **the workbook of `workbook` in `ras.toml` is loaded as a file**, and the program reads and writes that workbook's cells. Formulas are calculated by the GridCraft calculation engine used by xljs (`cool0707/xljs`; spreadsheet-core's `gridcraft/`, including changes to match Japanese Excel).

* **Structure:** The Node addon `ras_book.node` (`crates/ras-book`) holds the workbook. Reading and writing the workbook uses spreadsheet-core (the fork of umya-spreadsheet, on the same branch `main` as xljs; the reading and writing shared by xljs and RAS is gathered there: spreadsheet-core's README), and calculation is done by GridCraft, with that part in `crates/ras-workbook` (the part through which the engine reads and writes the workbook is spreadsheet-core's `spreadsheet-calc`, shared with xljs). The Excel object model (`Application`, `Workbooks`, `Workbook`, `Worksheets`, `Worksheet`, `Range`, `Names`, `WorksheetFunction`) is implemented in JavaScript by `ras-excel.js`. The generated code calls it with the same `$rt.get` / `$rt.put` / `$rt.call` as for COM, so the build output does not change.
* **Conditions for use:** The runtime receives the addon in the environment variable `RAS_BOOK_ADDON`, and uses the stand-in when there is no COM addon (`RAS_COM_ADDON`), or when there is a COM addon but Excel is not installed (the `Excel.Application` ProgID is not registered). If the VS Code extension setting `ras.debug.excel` (`excel` in `launch.json`) is `auto` (the default), Excel is used on Windows and the stand-in elsewhere; `standIn` uses the stand-in even on Windows; `excel` uses only Excel. The workbook is loaded when the program first uses an Excel object, and this is shown in the debug console. If `workbook` is not specified, it runs with an empty workbook (one sheet).
* **Calculation:** As with Excel's automatic calculation, when a cell is rewritten, the formulas that depend on that cell are recalculated before the next value is read. When a workbook is opened, the saved calculation results are used, and only formulas with no saved result and formulas that change every time, such as `NOW` / `RAND`, are calculated. Formulas that contain functions the engine does not have (hand-written VBA user-defined functions, add-in functions), references to other workbooks, or data tables are not calculated, and their saved values are used as is (the same treatment as xljs's `book.calculate()`; xljs's `docs/design/calc-design.md`).
* **`@udf`:** The formulas of the cells (those of the workbook and those the program writes) call the project's `@udf` functions. As in Excel, a function is called again only when the values of its arguments change (a call with the same arguments from the same cell uses the result before). When the function calls `Application.Volatile`, its cell is calculated again whenever the workbook calculates (a cell is written, `Calculate`), as Excel's volatile functions are. `CalculateFull` calls every function again. When a workbook is opened, the saved values are used. A reference argument is passed to a parameter of a type of one value (`string`, `boolean`, the number types, `Date`) as the value of its top-left cell, converted as VBA converts it, and to a parameter of another type (`Excel.Range`, `any` and so on) as a `Range`. Arrays (array constants, array results) are passed as 1-based arrays. When the function raises a run-time error, the call is `#VALUE!`, as in Excel. In the function, `Application.Caller` and `Application.ThisCell` return the cell of the formula. The functions are called between calculations, so a cell with a formula not calculated yet reads as an error value in the function (pass the values a function uses as its arguments). Hand-written VBA functions cannot be called (see "Calculation" above).
* **`@udf` from formulas outside the cells:** The formulas of conditional formats, the formulas of input rules (data validation), `Evaluate` (`[...]` and `WorksheetFunction` too) and the formulas that refer to other workbooks (worked out again by `UpdateLink` / `ChangeLink`) call the `@udf` functions as the formulas of the cells do (through defined names too). The results are kept where those of the cells are, and a call with the same arguments from the same cell is not made again. A function is called again when the values of its arguments change (the values of the cells it is given), a volatile one when the workbook calculates, and every one after `CalculateFull`.
  * `Evaluate` and `Range.DisplayFormat` run the functions and answer with their values, as Excel does (a function runs while `Evaluate` is being called; a function may call `Evaluate` itself). In the function, `Application.Caller` is the cell the formula is worked out for (A1 of the sheet for `Evaluate`; an error value in Excel).
  * A conditional format gives no format when the function raises an error or returns an error value, as for a formula that is an error value. A function that reads the format it decides (the `DisplayFormat` of its cell) sees the cell without that format (the call is not repeated). Sorting and filtering by color or icon (`Range.Sort`, `AutoFilter`) run the functions first.
  * In run mode (§14.10.11, the editor's sheet panel), the functions the conditional formats and the input rules call are run before a request is answered. RAS on web draws the sheets with their results. When a value is typed into a cell whose input rule calls a function, the function runs with the value in the cell, and the entry is taken back with the rule's message when the rule does not allow it (the same outcome as in Excel).
  * Where no program runs (`ras book view`, the workbook file the editor's sheet panel draws, RAS on web outside run mode) and in `ras book edit`, the functions cannot be run and a call in these formulas is `#NAME?` (the conditional format is not applied, and a "Custom" input rule refuses the entry).
* **Manual calculation:** Setting `Application.Calculation` to manual (`xlCalculationManual`) stops calculation, as in Excel. Rewriting a cell does not recalculate formulas; they are calculated when `Calculate` is called (`Application` / `Workbook` / `Worksheet` / `Range`; each calculates all pending formulas) and when it is set back to automatic. `CalculateFull` recalculates all formulas. Even in manual mode, a formula entered into a cell is calculated once at the time it is entered (a dynamic array formula spills right away; formulas that reference it are not calculated). The calculation mode is held as the workbook's setting (`calcPr`), and a workbook saved with "Set precision as displayed" is calculated with that precision. The same applies during `fastMode()` / `suspendCalc()` (§10). If a workbook saved with manual calculation is loaded as the project's workbook, it starts in manual mode, as when Excel first opens that workbook, and this is shown in the debug console. The calculation mode is written to the saved workbook, and in manual mode, if `CalculateBeforeSave` is `True` (the default), calculation is performed before saving.
* **Values:** The same mapping as for COM (§14.10.3). If the cell's number format is a date, `Value` is a date and `Value2` is a number (with a format that shows no year, month, day or era, such as a time alone, `h:mm`, `[h]:mm:ss`, `mm:ss`, or a weekday alone, `aaa`, `Value` is a number too, as in Excel). `Formula` of a cell a date or a time was entered into is the text of its number (`46024`). A string assigned to `Value` is interpreted as when entered into the cell in Excel (`"123"` becomes a number, `"2026/3/4"` becomes a date with the number format `yyyy/m/d` applied, `"=A1*2"` is a formula, and a leading `'` makes it a string). A cell whose number format is text (`@`) stays a string. As in Excel, a date number format is applied to a cell into which a date was entered, and to a cell into which a formula that references `TODAY()` or a date cell (`=A1+1`) was entered. Cell error values use `CVErr` numbers (`#N/A` is 2042).
* **Formulas:** `Formula` is written as an Excel formula without dynamic arrays (where a range is used as a single value, implicit intersection applies). `Formula2` spills as a dynamic array formula. When one formula is entered into multiple cells, relative references are shifted per cell. Reading and writing `FormulaR1C1` and moving a formula's relative references with `Range.Copy Destination:=` are also supported.
* **Supported members:** `Range`: `Value` / `Value2` / `Formula` / `Formula2` / `FormulaR1C1` / `Text` / `NumberFormat` / `HasFormula`, `Cells` / `Item` / `Rows` / `Columns` / `Range` / `Offset` / `Resize` / `End` / `CurrentRegion` / `EntireRow` / `EntireColumn` / `Areas` / `Address` / `Count` / `Row` / `Column`, `Left` / `Top` / `Width` / `Height` (position and size; below), `ClearContents` / `Clear` / `ClearFormats` / `Copy` / `Cut` / `PasteSpecial` / `Insert` / `Delete` / `FillDown` / `FillRight` / `Sort` / `RemoveDuplicates` / `AutoFilter` / `AdvancedFilter` / `SpecialCells` / `Find` (including the wildcards `*` / `?` / `~`) / `FindNext` / `FindPrevious` / `Select` / `Activate`, `For Each`, and formatting (below). `Worksheet`: `PageSetup` (below) / `Name` / `CodeName` / `Index` / `Visible` / `Cells` / `Range` / `Rows` / `Columns` / `UsedRange` / `Activate` / `Delete` / `Move` / `Copy` (within the workbook, and to another workbook or a new one: below) / `Paste` / `Sort` / `AutoFilter` / `AutoFilterMode` / `FilterMode` / `ShowAllData` / `Evaluate`. `Worksheets.Add`, `Workbooks.Add` / `Open`, `Workbook.Save` / `SaveAs` / `Close`, `Names.Add`, and `Application.Intersect` / `Union` / `Evaluate` / `ActiveSheet` / `ActiveCell` / `Selection` / `Calculation` / `Calculate` / `CutCopyMode`. `WorksheetFunction` can call every function the engine has (about 490). When the result is an error value, `WorksheetFunction.X` raises error 1004 and `Application.X` returns the error value.
* **Multiple areas:** `Union`, `SpecialCells`, and `Range("A1:B2,D4")` return a range made of multiple areas. `Areas`, `Count`, `Address`, `For Each`, `EntireRow` / `EntireColumn`, `Offset`, writing values, formulas, and formats, `Clear`, `Delete`, and `Copy` (for areas with aligned rows or columns) apply to all areas. Reading values and `Rows` / `Columns` / `Resize` and the like look only at the first area, as in Excel.
* **Inserting and deleting cells:** `Range.Insert` / `Range.Delete` support whole rows, whole columns, and cell-level shifts (`xlShiftDown` / `xlShiftToRight` / `xlShiftUp` / `xlShiftToLeft`; if omitted, it is decided by the shape of the range, as in Excel). As in Excel, formats, merged cells, filters, the ranges of data validation and conditional formatting, and tables move together with the cells, and the references in formulas and names across the whole workbook are updated (a reference to a deleted cell becomes `#REF!`). Inserted cells inherit the format of the cell above or to the left (below or to the right if `CopyOrigin` is `xlFormatFromRightOrBelow`). Operations that Excel rejects (pushing non-empty cells off the sheet, splitting an array formula, merged cells, or a table) are error 1004. **A `Range` held in a variable does not follow insertions and deletions, unlike Excel** (even after `rows(1).insert()`, the `r` in `const r = ws.range("A5")` stays at A5).
* **Clipboard:** Only cutting, copying, and pasting within Excel are supported (nothing is exchanged with other applications). `Range.Copy` / `Range.Cut` (with or without a destination), `Worksheet.Paste`, `Range.PasteSpecial` (`xlPasteAll` / `xlPasteValues` / `xlPasteFormulas` / `xlPasteFormats` / `xlPasteValuesAndNumberFormats` / `xlPasteFormulasAndNumberFormats` / `xlPasteAllExceptBorders` / `xlPasteColumnWidths` / `xlPasteValidation`, `Operation`, `SkipBlanks`, `Transpose`), and `Application.CutCopyMode`.
  * As in Excel, the copy source is remembered as the range itself, and the contents at the time of pasting are pasted together with formats and merged cells. Copied formulas have their relative references shifted. The formulas in cut cells keep their references, and references to the cut cells (including those from other sheets) follow them to the destination.
  * If the paste destination is an integer multiple of the size of the copy source, it is pasted repeatedly; otherwise it is pasted once from the top-left cell. Rows hidden by a filter are not copied. The pasted range becomes the selection.
  * `Range.Insert` during a copy or cut becomes "insert copied cells", as in Excel (inserting cut rows or columns within the same arrangement closes up the original location).
  * As in Excel, changing a cell's value or format cancels the copy or cut (`CutCopyMode` returns to 0, and a later `PasteSpecial` / `Paste` is error 1004). Pasting what was copied does not cancel it. What was cut is canceled after being pasted once.
  * To another workbook, only values or formulas and number formats are pasted (other formats do not carry over; `Operation` / `Transpose` are errors). Pasting only comments (`xlPasteComments`) is error 1004. Pasting only data validation (`xlPasteValidation`) replaces the validation of the destination with that of the copied range (within one workbook). `Range.Clear` takes the validation away too (`ClearContents` / `ClearFormats` keep it, as in Excel).
* **Sorting and filtering:**
  * `Range.Sort` (up to 3 keys, `Header`, `MatchCase`, `Orientation`) and `Worksheet.Sort` (`SortFields.Add` / `Add2` / `Clear`, `SetRange`, `Header`, `Apply`). The order is the same as Excel (numbers, text, `FALSE`, `TRUE`, error values; empty cells come last in both ascending and descending order). Formulas have their relative references shifted, and formats move with the cells. Hidden rows are not moved. Strings are compared by the characters themselves, not by phonetic readings (furigana). With `SortOn` of `SortFields.Add` it also sorts by the cell color (`xlSortOnCellColor`), the font color (`xlSortOnFontColor`) or the icon of a conditional format (`xlSortOnIcon`). The color is `SortField.SortOnValue.Color` (no fill / the automatic color when not set), the icon is set with `SortField.SetIcon` (`Workbook.IconSets(…).Item(…)`; the cells with no icon when not set); as in Excel, the rows whose cell shows it (counting the colors and icons conditional formats give) move to the top (the bottom with `xlDescending`) and the other rows keep their order. For font colors, the automatic color counts as black (0). A value out of range for `SortOn` / `Order` is an error (1004 in `Add`, 5 for the properties); `SortOnValue` of a key by values and `SetIcon` on a key not by icon are 1004. Sorting by a custom list (`CustomOrder`) and `xlSortTextAsNumbers` are not supported (1004). The sort settings are not saved in the workbook (Excel saves them as `sortState`).
  * `Range.AutoFilter`: comparisons (`"=Tokyo"`, `">=10"`, `"<>"`, the wildcards `*` `?`) and their `xlAnd` / `xlOr`, value lists (`xlFilterValues`), top and bottom (`xlTop10Items` / `xlBottom10Items` / `xlTop10Percent` / `xlBottom10Percent`), the cells' color (`xlFilterCellColor` with the color in `Criteria1`, `xlFilterNoFill`), the font's color (`xlFilterFontColor`, `xlFilterAutomaticFontColor`) and icons (`xlFilterIcon` with `Workbook.IconSets(XlIconSet).Item(number)`, `xlFilterNoIcon`). Colors and icons are compared with what the cells show, as in Excel (what a conditional format gives them, else the cells' own format), and a cell whose font has no color of its own (the theme's text color too) is "automatic". As in Excel, equality is compared with the cell's displayed text and magnitude with the value. `Worksheet.AutoFilterMode` / `FilterMode` / `ShowAllData` / `AutoFilter` (`Range`, `Filters(i).On`). Filter conditions are saved in the workbook (those by color or icon as Excel writes them: `colorFilter` with a `dxf` of the styles, `iconFilter`). As in Excel, the rows stay shown or hidden when values or colors change after a filter was set, and the filter is not applied again when the workbook is saved (the saved workbook has the rows as they were in the run). Dynamic filters (`xlFilterDynamic`) and sorting by color or icon are not supported.
  * `Range.AdvancedFilter`: a criteria range (each row below the headings is an OR, and within a row is an AND; strings are prefix matches), `xlFilterInPlace` / `xlFilterCopy` (the columns can be chosen with the headings of the extract range), and `Unique`. Conditions by formula are not supported.
  * `Range.RemoveDuplicates`, `Hidden` of rows and columns, and `Range.SpecialCells` (`xlCellTypeVisible` / `xlCellTypeConstants` / `xlCellTypeFormulas` / `xlCellTypeBlanks` / `xlCellTypeLastCell`; if nothing is found, error 1004, as in Excel). `SUBTOTAL` / `AGGREGATE` calculate excluding rows hidden by a filter (and, depending on the function number, rows hidden manually).
* **Window splits:** `Window.Split` (True splits above and to the left of the active cell; False takes the split and frozen panes away), `SplitRow` / `SplitColumn` (counted from the top left cell shown; a split within a row or a column counts the part of it), `SplitVertical` / `SplitHorizontal` (the height and width above and to the left of the split, in points), and `FreezePanes` (True freezes at the split, rounded; False puts panes frozen at a split back to the split). A split that is not frozen is saved in the workbook as Excel 2021 writes it: `xSplit` / `ySplit` of the `pane` are twentieths of a point from the top left of the window with its headings, worked out from the heights of the rows, the widths of the columns, the zoom, and the size of the headings Excel 2021 draws with the default font (游ゴシック 11; measured at 50, 75, 85, 100, 150 and 200%, in proportion between), and read back the same way; the row headings are as wide as the number of the first row shown (three digits at least).
* **External links:** `Workbook.LinkSources(xlExcelLinks)` lists the workbooks the workbook links to now (after links are broken or changed), as Excel shows their paths. A formula that uses another workbook (`[1]Sheet1!A1` in the file) keeps the value it was saved with and its formula, which is saved again with the value the cell has; `Range.Formula` shows it as Excel does while that workbook is closed (`='C:\folder\[source.xlsx]Sheet1'!A1`). `BreakLink(name, xlExcelLinks)` (`name`: the path `LinkSources` gives, or the file name) makes every formula that uses the link its value (through a name, with other links, every cell of an array formula); the names that refer to it refer to `#REF!` (measured with Excel 2021; after a `ChangeLink` to it in the same run they keep it), and a link nothing uses any more goes from the file, the later links numbered again. `ChangeLink(name, newName, xlExcelLinks)` makes the formulas and names use `newName` and reads the values from it (`#REF!` when it is not there); a workbook linked to already becomes one link with it, otherwise the changed link becomes the last one. `UpdateLink(name, xlExcelLinks)` (every link without a name) reads the values again: each formula is worked out by the engine with the values of the cells it refers to (ranges as array constants) until nothing changes; references to other links use the values their parts keep (`sheetDataSet`); the values read are written to the link's part. `LinkInfo(name, xlLinkInfoStatus)` is 0 (read again in this run), 1 (the file is not there) or 3 (not read again since it was opened), `#VALUE!` for no such link, `#N/A` for other information. A link it does not have is error 1004 (the plain message for `BreakLink`, "Unable to get the ChangeLink / UpdateLink property of the Workbook class" for the others, as Excel 2021). OLE and DDE links, and references of charts, conditional formats and validation, are not handled.
* **Hyperlinks:** `Worksheet.Hyperlinks` / `Range.Hyperlinks` (`Count`, `Item`, `For Each`, `Add`, `Delete`), `Hyperlink` (`Address`, `SubAddress`, `ScreenTip`, `TextToDisplay`, `Name`, `EmailSubject`, `Range`, `Type`, `Follow`, `Delete`), `Range.ClearHyperlinks`, and `Workbook.FollowHyperlink`. As in the file, hyperlinks are held on the cell (and saved in the workbook), and move together with cells when cells are inserted or deleted.
  * `Hyperlinks.Add`: As in Excel, gives the range of `Anchor` one link (one for each area of a range of several areas; the link of the last area is returned). A link of the same range is replaced; links whose ranges only overlap it stay (a cell with both has a `Hyperlinks.Count` of 2). If there is `TextToDisplay`, it is entered into the first cell; if not, the address is entered only when the first cell is empty (`Change` is raised). An underline and a color (`#0563C1`) are applied to all the cells of the range, as with Excel's "Hyperlink" style. The links of a range (`Range.Hyperlinks`, and those `Delete` and `ClearHyperlinks` remove) are, as in Excel, the links that hold the range or lie in it, not those that only partly overlap it; a link is removed whole. Hyperlinks on shapes cannot be created.
  * `Follow`: For a location within the workbook (`SubAddress`; no address, or the file is this workbook), it selects that range (the sheet switch and `SelectionChange` occur). Other addresses (URLs, other files) are not opened, and a message saying it would open them is shown in the debug console. Then `FollowHyperlink` of the sheet with the link and `SheetFollowHyperlink` of the workbook are raised (the table below). `Workbook.FollowHyperlink` only moves to the location and raises no events.
  * `Hyperlinks.Delete` / `Hyperlink.Delete` remove the link and the underline and color, and `ClearHyperlinks` removes only the link (the appearance stays). `Clear` also removes the link, and `ClearContents` keeps it.
  * Hyperlinks do not move with sorting, cutting, or copying (and are not copied). A link that has both an address and a location (such as a link to a cell in another workbook) keeps both (`Address` and `SubAddress`).
* **Notes (comments):** `Range.AddComment`, `Range.Comment` (the note of the top-left cell of the range, or `Nothing`), `Range.ClearComments`, `Worksheet.Comments` (`Count`, `Item`, `For Each`; by rows), and `Comment` (`Text`, `Author`, `Visible`, `Delete`, `Next`, `Previous`, `Parent`). As in the file, notes are held on the sheet (Excel's "notes", the legacy comments: `comments1.xml` and their VML boxes) and go into the saved workbook, so `ras book view` (the red triangle of the cell and the note) and `ras book dump` ("Note:" in the outline of the sheet) show them. They move together with cells when cells are inserted or deleted.
  * `AddComment(text)`: Adds a note to the top-left cell, by `Application.UserName`. A cell that has a note cannot get another (error 1004, as in Excel).
  * `Comment.Text(text, start, overwrite)`: Without arguments, returns the text of the note. With `text` only, replaces the whole text; with `start`, inserts it at that character (overwriting when `overwrite` is `true`). `Visible` is whether the note is always shown, and is saved in the workbook.
  * The boxes of the notes are in `Shapes`, as in Excel, after the other shapes and the controls, in the order the notes were made (`Type` is `msoComment` (4), `Visible` whether the note is always shown; `Comment.Shape` is the same object). Each is named `Comment N` by the VML shape id of its box (`_x0000_s1030` is `Comment 6`: its number in its block of 1024); a new note takes the id after the largest one of the sheet's VML (the ids of deleted notes are not used again). `Left`, `Top`, `Width`, `Height`, `TopLeftCell` and `BottomRightCell` are where the VML puts the box (`x:Anchor`) for a note of the file, and where Excel puts the box of a new note (15 pixels into the column to the right of the cell, 10 pixels above the top of the cell (2 pixels below it in the first row), 128 × 79 pixels). As in Excel, a box does not move when rows and columns change their sizes, and moves as far as its cell does when cells are inserted or deleted (not above or left of the first row or column deleted). A note whose box the file does not place raises error 1004. The formatting of the box is not read.
  * Notes do not move with sorting, cutting, or copying (and are not copied).
* **Threaded comments:** `Range.AddCommentThreaded(Text)`, `Range.CommentThreaded` (`Nothing` when the cell has none), `Worksheet.CommentsThreaded` (`Count`, `Item`, `For Each`; by rows) and `CommentThreaded`, as Excel of Microsoft 365 has them (by Microsoft's documentation). The Excel 2021 used for the checks does not offer threaded comments to VBA (`AddCommentThreaded` is run-time error 1004), so they are not compared with Excel.
  * `AddCommentThreaded(text)`: a comment on the top left cell, by `Application.UserName`, now. Error 1004 on a cell that has a comment or a note (and `AddComment`, for a note, is error 1004 on a cell that has a comment).
  * `CommentThreaded`: `Text([Text])` (with the argument the text is written again), `Author` (`Name`, `UserID`, `ProviderID`), `Date` (the computer's time), `Resolved` (assignable), `AddReply(Text)` (adds a reply and returns it; called on a reply, it replies to the same thread), `Replies` (`Count`, `Item`, `For Each`), `Parent` (the cell of a comment, the comment of a reply), `Next` / `Previous`, `Delete` (a comment with its replies; a reply alone). The members of a comment that is gone are error 424.
  * `Range.ClearComments` takes both the notes and the threaded comments away. `Worksheet.Comments` (the notes) does not hold the threaded comments.
  * Saved with the workbook as Microsoft 365 writes them (`xl/threadedComments/threadedComment<n>.xml`, the authors in `xl/persons/person.xml`), with the note that versions of Excel without threads show in their place (its author is `tc={id}`; it starts with "[Threaded comment]" and lists the texts of the comment and the replies), as Excel writes it. Mentions (@) cannot be made (those a workbook has stay until the text is written again).
* **Formatting:** The following formats are held in the workbook and saved. They move together with the cells when cells are inserted or deleted, copied or cut, or sorted. `Font` (`Name` / `Size` / `Bold` / `Italic` / `Underline` / `Strikethrough` / `Color` / `ColorIndex` / `Superscript` / `Subscript`), `Interior` (`Color` / `ColorIndex` / `Pattern` / `PatternColor`), `Borders` (`LineStyle` / `Weight` / `Color` / `ColorIndex`; each edge such as `Borders(xlEdgeBottom)`, `Borders` without an edge, and `BorderAround`), `HorizontalAlignment` / `VerticalAlignment` / `WrapText` / `ShrinkToFit` / `IndentLevel` / `Orientation`, `Locked` / `FormulaHidden`, `ColumnWidth` / `RowHeight`, `Hidden` (whole rows and columns), `Merge` / `UnMerge` / `MergeCells` / `MergeArea`, the number format `NumberFormat`, and the sheet tab color (`Tab.Color`). Reading from a range whose cells have different values returns `null`, the equivalent of VBA's `Null`. A format set on a whole row or column also applies to cells later written in that row or column. There is no screen, so **nothing is rendered**. `AutoFit` (of whole rows or columns, or of `Rows` / `Columns`; error 1004 for other ranges of cells) changes the column widths and row heights by estimating the widths of the text and the heights of the lines from the font's name and size (the same as `range` of `fit` of `ras book edit`; against Excel 2021, the row heights are the same and the column widths about a character apart). Other formatting properties (`ThemeColor`, `TintAndShade`, `Style`, and so on) accept any value and return the value that was set when read from the same range, but are not saved.
* **Fills, replacing and the formats of characters:** Checked against the same operations in Excel 2021, values and `Change` events.
  * `Range.AutoFill(Destination, Type)`: `Destination` is the range and more cells of it one way, up or down, left or right (else error 1004). `xlFillDefault` (the default) does what the fill handle does: two numbers or more, dates and numbered texts (`No.1`) become series, the others are copied (one number is copied). `xlFillCopy` copies; `xlFillSeries` makes one number go up by 1 too. The other kinds are not there. `Change` is of the cells added. The same implementation as `autofill` of `ras book edit`.
  * `FillUp` / `FillLeft`: The last row (column) copied to the other cells. `Change` is of the whole range (as in Excel).
  * `Range.Replace(What, Replacement, LookAt, , MatchCase)`: `What` replaced in the formulas of the cells (the values of cells without one), with Excel's wildcards (`*`, `?`, `~`), `xlWhole` (only when the whole cell matches) and `MatchCase` (case is not told apart by default). A range of one cell is that cell only (as in Excel). `Change` is raised for each cell replaced in. Replacing formats (`SearchFormat` / `ReplaceFormat`) is not there.
  * `Range.Characters(Start, Length)`: The `Length` characters from `Start` of the text of the cells (to the end without it). `Text` (assigning replaces the characters; what is put in has the format of the first of them), `Caption`, `Count`, `Insert` (as assigning `Text`), `Delete` and `Font` (`Name`, `Size`, `Bold`, `Italic`, `Underline`, `Strikethrough`, `Color`, `Superscript`, `Subscript`; `Null` when the characters differ). The formats are saved in the workbook (as the `runs` of `set` of `ras book edit`). `Text` of a cell of a number or a formula is error 1004, as in Excel.
  * Furigana: `Range.Phonetics` (`Count`, `Item`, `Add(Start, Length, Text)`, `Delete`; an item's `Start`, `Length`, `Text`, `Delete`), `Range.Phonetic` (`CharacterType`, `Alignment`, `Text`), `Characters.PhoneticCharacters`, `Range.SetPhonetic` and `Application.GetPhonetic`. As in Excel 2021, the readings are kept in the characters of the cell (`CharacterType`), and change with them. `Add` is error 1004 for no characters, characters past the text, an empty reading, one over another, and a cell without text. `PhoneticCharacters` gives a reading only for just the characters it is of; assigning it replaces the readings over the characters. A value written over a cell drops its readings, even for the same text (the kind stays from text to text); a copy, a paste of all or of values, a cut, a sort and an autofill take them along. `SetPhonetic` and `GetPhonetic` take the readings from MS-IME, as Excel does (the reverse conversion of `MSIME.Japan` on Windows; `SetPhonetic` gives each word with kanji its reading, a word that does not begin a phrase, as 市 of 大阪市, joined to the one before, without the kana at its end). Where there is no MS-IME (macOS, Linux, RAS on web), `SetPhonetic` gives none and `GetPhonetic` gives the text with its kana as katakana, with a warning once. `Phonetic.Visible` and `Phonetics.Visible` are whether the furigana are shown (Show Phonetic Field; the cell's `ph`); assigning them sets every cell of the range (empty ones too; of whole rows or columns, those within the cells used). `Phonetic.Font` and `Phonetics.Font` are the font of the furigana (the font of Phonetic Settings): `Name`, `Size`, `Bold`, `Italic`, `Underline` (`xlUnderlineStyleSingle`, `Double`, `SingleAccounting`, `DoubleAccounting`, `None`), `Color` and `ColorIndex` (`xlColorIndexAutomatic`: the automatic colour) are saved in the workbook, set on every cell of the range (read from the first). Other settings (`ThemeFont` and the like) are remembered while the program runs.
* **Page breaks:** Checked against the same operations in Excel 2021, where the breaks are and of which kind.
  * `Worksheet.HPageBreaks` / `VPageBreaks`: where each page from the second starts in the first area printed (the print area; without one, from A1 to the last cell used). Those Excel works out from the paper (its size, orientation, margins, scaling or fit to pages; `xlPageBreakAutomatic`) and those set by hand (`xlPageBreakManual`). `Count`, `Item`, `For Each`, `Add(Before)` (row 1 or column A is error 1004), `HPageBreak.Location` (the cell in the first column of the print area; column A for one set by hand), `Type`, `Extent` and `Delete` (one Excel works out stays, as in Excel). With A4 and the default margins the breaks are where Excel puts them; with other fonts and settings they can be a row or a column off.
  * Assigning a cell to `HPageBreak.Location` / `VPageBreak.Location` moves the break to the row (column) of that cell, as dragging its line in the page break preview does. The break is one set by hand from then on, and the breaks set by hand from where it was to where it goes are taken away. Moved to the first row (column) of the area printed, the break goes. Out of the area printed is error 1004. Moved down (right) so that the page before it no longer fits the paper, `PageSetup.Zoom` gets smaller until it does (the title rows and columns counted), and the breaks Excel worked out before it stay where they are, set by hand. On a sheet fitted to pages (`Zoom = False`) the scale stays (and the breaks of a direction fitted to a number of pages cannot be moved). `DragOff(Direction, RegionIndex)` takes a break set by hand away. A break Excel worked out, dragged off down or to the right, scales everything from the page before it to the end of the area onto one page (up or to the left, nothing happens).
  * `Range.PageBreak`: `xlPageBreakManual` when a break set by hand is above whole rows (left of whole columns). Other ranges are error 1004 to read. Assigning puts a break there or takes it away (on cells, above and left of them). `Worksheet.ResetAllPageBreaks` takes away every break set by hand. The breaks set by hand are saved in the workbook (as `pageBreak` of `ras book edit`).
* **Workbook protection:** `Workbook.Protect(Password, Structure, Windows)` protects the structure of the workbook's sheets (`Structure` is `True` when omitted; with `False` nothing happens; `Windows` is ignored, as in Excel 2013 and later, and `ProtectWindows` is always `False`). `Unprotect(Password)` takes the protection off. A workbook protected with a password gives error 1004 for another password, or none ("The password you supplied is not correct. …"); one protected without a password is unprotected with any. `Unprotect` on a workbook that is not protected does nothing. `Protect` on a protected workbook takes the protection off, as in Excel (the password is checked). While `ProtectStructure` is `True`, `Worksheets.Add`, `Worksheet.Delete` / `Move` / `Copy` (within the workbook), and assigning `Name`, `Visible` or `Tab.Color` are error 1004 ("Workbook is protected and cannot be changed."). Editing cells, inserting and deleting rows and columns, defining names, protecting a sheet and copying a sheet to another workbook stay possible. The protection is saved with the workbook (`workbookProtection`; the password as Excel hashes it, SHA-512). Checked against the same operations in Excel 2021: the states and the errors. `Worksheet.Protect` / `Unprotect` do nothing (`ProtectContents` is always `False`).
* **Page setup:** `Worksheet.PageSetup`. The settings below are the workbook's: read from it, written to it and saved (the same as `pageSetup` of `ras book edit`). Checked against the same operations in Excel 2021: the values and the errors. There is no printing (`PrintOut`, `PrintPreview`).
  * `Orientation` (`xlPortrait` / `xlLandscape`), `PaperSize` (`XlPaperSize`; a sheet that names no paper is taken as A4), `Order` (`xlDownThenOver` / `xlOverThenDown`), `BlackAndWhite`, `CenterHorizontally` / `CenterVertically`, `PrintGridlines`, `PrintHeadings`, `FirstPageNumber` (`xlAutomatic` or a number, 0 or more; negative numbers are not handled).
  * `Zoom` is a percentage from 10 to 400 (fractions are cut off), or `False` to fit the sheet to pages. `FitToPagesWide` / `FitToPagesTall` are a number of pages from 1 (fractions are cut off), or `False` for automatic. They can be set while `Zoom` is a number and are used once `Zoom = False` (as in Excel).
  * `LeftMargin` / `RightMargin` / `TopMargin` / `BottomMargin` / `HeaderMargin` / `FooterMargin` are in points (`Application.CentimetersToPoints` / `InchesToPoints` convert).
  * `LeftHeader` / `CenterHeader` / `RightHeader` / `LeftFooter` / `CenterFooter` / `RightFooter` hold their text with Excel's codes as they are (`&P`, `&N`, `&D`, `&T`, `&F`, `&A`, `&"font,style"`, `&14` and so on). The left, center and right sections together take up to 255 characters. `&L` / `&C` / `&R` inside a text start another section from there (as in Excel).
  * `PrintTitleRows` / `PrintTitleColumns` read as `"$1:$2"` / `"$A:$B"` (the sheet's name `_xlnm.Print_Titles`). Rows take `"1:2"` or a range of cells (its rows), columns `"A:B"` or a range of cells (its columns), and `""` takes them away. A single number, another sheet and several areas are errors. Title rows take their room on the pages that start after them (`HPageBreaks` follows).
  * A value Excel does not take (a `Zoom` out of range, `Orientation = 3`, `Zoom = True` and so on) is run-time error 1004, as in Excel ("Unable to set the … property of the PageSetup class").
  * `Draft`, `PrintComments` (`xlPrintNoComments` / `xlPrintSheetEnd` / `xlPrintInPlace`; another value is 1004) and `PrintNotes` (`True` is `xlPrintSheetEnd`, `False` `xlPrintNoComments`), `PrintErrors` (`xlPrintErrorsDisplayed` / `Blank` / `Dash` / `NA`; another value is run-time error 5), `DifferentFirstPageHeaderFooter` / `OddAndEvenPagesHeaderFooter` / `ScaleWithDocHeaderFooter` / `AlignMarginsHeaderFooter`.
  * `Text` of `LeftHeader` and the others of `FirstPage` / `EvenPage`: the headers and footers of the first page and of the even pages (they can be set, and stay, while `DifferentFirstPageHeaderFooter` and the like are `False`). A section too long by itself is 1004; over 255 characters with the other sections is error 7 (as in Excel 2021). `Text` of the sections of `OddPage` is error 438, as in Excel 2021.
  * The pictures of headers and footers: the `Graphic` of `LeftHeaderPicture` and the others and of `FirstPage.CenterHeader.Picture` and the others. A picture file assigned to `Filename` puts it in (a missing file is 1004, `""` takes it away); `Height` / `Width` (points; the proportions are kept) read and change its size. A picture is printed where its section's text has `&G` (`Filename` does not add `&G`, as in Excel). `Filename` before a picture is put in is 1004; for a picture of a workbook opened, it is the file's name without its extension.
  * `Worksheet.Copy` copies the page setup, with the print area and the print titles (of the settings of the three items above, those the program changed are not copied).
* **Text to Columns:** `Range.TextToColumns(Destination, DataType, TextQualifier, ConsecutiveDelimiter, Tab, Semicolon, Comma, Space, Other, OtherChar, FieldInfo)` takes the texts of the cells of one column apart at delimiters (`xlDelimited`) or at fixed widths (`xlFixedWidth`; the first of each pair of `FieldInfo` is where a field starts) and enters the pieces from `Destination` (the column itself when omitted) to the right. Checked against the same operations in Excel 2021: the formulas, the types of the values, the number formats and the errors.
  * What is taken apart is what the cell holds (of a formula cell the text of the formula, not its value); empty cells are skipped. A piece is read as when typed into the cell (`"123"` is a number, `"2026/1/2"` a date with its number format, a piece that starts with `=` a formula). An empty piece clears its cell. A cell formatted as text (`@`) stays so (with the number in it) unless what is entered implies a format (dates, percentages and so on).
  * `FieldInfo` is an array of pairs `[field number, XlColumnDataType]`: `xlGeneralFormat` (as typed), `xlTextFormat` (text; the cell gets the format `@`), `xlMDYFormat` to `xlYDMFormat` (read as a date in that order), `xlSkipColumn` (the field is left out). Delimiters between two `TextQualifier` characters (`xlTextQualifierDoubleQuote` / `SingleQuote` / `None`) are text, and two qualifiers in a row are one qualifier character.
  * An argument left out is as the last call that worked had it (the application remembers it, as in Excel; at first: at tabs, with the qualifier `"`). A program that calls it more than once writes `False` for the delimiters it does not use.
  * A range of two or more columns, and one with nothing to take apart, are error 1004. The cells written raise no `Change` / `SheetChange` (as in Excel). Cells are written over without the prompt (`DisplayAlerts`).
* **Charts:** The charts on a sheet (`ChartObjects`, and the charts among `Shapes`). Handled are the 25 kinds `chart` of `ras book edit` makes (clustered, stacked and 100% stacked columns and bars; lines, with markers and stacked; pie; doughnut; areas; scatter with markers, straight or smooth lines; radar). A workbook's charts of other kinds (3-D, stock, bubble, combined charts and so on) appear among `Shapes` as shapes, and the members of their `Chart` raise error 445. Checked against the same operations in Excel 2021: the kinds, the series, the titles, the legends and the errors.
  * `Worksheet.ChartObjects` (`Count`, `Item(name | number)`, `For Each`, `Add(Left, Top, Width, Height)`, `Delete`) and `ChartObject` (`Name`, `Chart`, `Left` / `Top` / `Width` / `Height`, `TopLeftCell` / `BottomRightCell`, `Index`, `Visible`, `Placement`, `Delete`). `Add` makes a clustered column chart without series (no title, the legend at the right). A name that is not there is error -2147024809, a number out of range error 1004 (as in Excel).
  * `Shapes.AddChart2(Style, XlChartType, Left, Top, Width, Height)` / `AddChart`: a chart of the cells selected on the sheet (of one cell: the data around it), as Insert > Charts makes it (with a title, the legend at the bottom; at the top for a radar chart). With empty cells it has neither series nor legend. Without a place it is 360 × 216 points (Excel puts it in the middle of its window). `Shape.HasChart`, `Shape.Chart` (error -2147024809 for a shape that is not a chart).
  * `Chart`: `ChartType` (the `XlChartType` of the 25 kinds above; others are a run-time error), `SetSourceData(Source, PlotBy)` (a first row with text holds the names of the series, a first column with text or dates the categories, an empty top left cell makes both; without `PlotBy`, the rows when the data is wider than tall, and a chart that has series keeps its direction; a scatter chart without a column of categories takes the first column as x), `PlotBy`, `HasTitle`, `ChartTitle.Text` / `Caption` (a title given no text is the name of the only series, else "Chart Title"; `ChartTitle` of a chart without a title is error -2147024809), `HasLegend`, `Legend.Position` (`Legend` of a chart without one is error 1004), `SeriesCollection` (`Count`, `Item(number | name)`, `For Each`) and `Series` (`Name`, `Formula` (`=SERIES(name,categories,values,order)`), `Values` / `XValues` (arrays from 1), `PlotOrder`, `Delete`).
  * The charts are saved with the workbook: those the program made, changed or deleted are written into the file when it is saved, as the edits `chart` (and the deletion of `object`) of `ras book edit`. A chart of the workbook whose kind or series are changed gets the colors, fonts and other formats of a new chart. Moving and sizing a chart of the workbook stays in the run only, as with the other shapes.
* **Outline:** Groups of rows and columns (Data > Outline). Checked against the same operations in Excel 2021: the levels of the rows and columns, which are hidden, and `ShowDetail`. The groups are saved in the workbook (the same implementation as `group` / `ungroup` and `outline` of `ras book edit`).
  * `Range.Group` / `Ungroup`: makes whole rows or columns, or a range taken with `Rows` / `Columns`, one level deeper (or one less). Of any other range of cells the columns are grouped, as in Excel. There are 8 levels at most (`OutlineLevel` 8; error 1004 when none of the rows or columns can go deeper). `Ungroup` of a range that is not grouped is error 1004. Grouping the items of dates and numbers (the arguments `Start`, `End`, `By`, `Periods`) is not there.
  * `Range.OutlineLevel`: 1 (in no group) to 8. `Null` when the levels differ; reading or assigning it on a range that is not whole rows or columns is error 1004.
  * `Range.ShowDetail`: of one row (column), whether the detail it sums up is shown. Assigning `False` collapses it, `True` expands it. A row inside a group that is not a summary row stands for the summary row of its group. A row that has nothing to do with a group, and one that is already in that state, are error 1004 (as in Excel). A group that was collapsed inside stays collapsed when the outer one is expanded. When rows or columns are hidden directly with `Hidden` and all the rows of a group are hidden, its summary row becomes collapsed.
  * `Worksheet.Outline`: `ShowLevels(RowLevels, ColumnLevels)` (shows down to that level and hides the deeper rows and columns; 0 or nothing leaves a direction as it is; both omitted, and 9 or more, are error 1004; rows and columns in no group are left as they are), `SummaryRow` (`xlSummaryBelow` / `xlSummaryAbove`) and `SummaryColumn` (`xlSummaryOnRight` / `xlSummaryOnLeft`) (on which side of a group its summary is; on a sheet with a table assigning them is error 1004, as in Excel), `AutomaticStyles` (only remembered).
  * `Range.ClearOutline`: ungroups the rows and columns of the range (of one cell: of the sheet). The rows and columns that were in a group are shown. `AutoOutline` and `Subtotal` are not there.
* **Tables, input rules and conditional formats:** Those of the workbook are read from the workbook as it is at that moment (`Book.tables` / `validations` / `conditions` of `ras_book`). Input rules and conditional formats added, changed and deleted are saved in the workbook. Checked against the same operations in Excel 2021.
  * `Worksheet.ListObjects` (`Count`, `Item(name | number)`, `For Each`) and `ListObject` (`Name`, `DisplayName`, `Range`, `HeaderRowRange`, `DataBodyRange` (`Nothing` without data rows), `TotalsRowRange`, `ShowHeaders`, `ShowTotals`, `ShowAutoFilter`, `TableStyle.Name`, `ListColumns` (`Name`, `Index`, `Range`, `DataBodyRange` and `Total` of a `ListColumn`), `ListRows` (`Count`, and `Range` and `Index` of `Item(number)`)), and `Range.ListObject` (the table of the top-left cell of the range, or `Nothing`). Read only: tables are not made or changed (`ListObjects.Add`, `Resize`, `ListRows.Add` and the like are not there).
  * `Range.Validation`: What it reads is the input rule of the top-left cell of the range (`Type`, `Operator`, `Formula1` / `Formula2`, `AlertStyle`, `IgnoreBlank`, `InCellDropdown`, `ShowInput` / `ShowError`, `InputTitle` / `InputMessage`, `ErrorTitle` / `ErrorMessage`); on a cell without one, error 1004 as in Excel. As in Excel, `Formula1` gives numbers and the items of a list as they are (`10`, `a,b`) and references and formulas with `=` (`=$B$1:$B$5`). `Add` (error 1004 when a cell of the range has a rule, as in Excel: `Delete` it first), `Modify`, `Delete` and assigning the properties are for all the cells of the range (the rules of other cells stay). `Value` and `IMEMode` are not there.
  * `Range.FormatConditions`: The conditional formats on cells of the range, in priority order (`Count`, `Item`, `For Each`). A `FormatCondition` has `Type` (`xlCellValue` and so on), `Operator`, `Formula1` / `Formula2` (always with `=`, as in Excel), `Text`, `Priority`, `StopIfTrue`, `AppliesTo`, `Interior.Color`, `Font` (`Color`, `Bold`, `Italic`), `NumberFormat` and `Delete`. `Add` makes a rule of `xlCellValue` or `xlExpression` on the range (last in priority), and assigning `Interior.Color` and the others gives it its format (saved as the differential format Excel writes). `FormatConditions.Delete` takes the rules off the cells of the range (the other cells keep them). Color scales, data bars, icon sets and the like cannot be added (`AddColorScale` and so on). `DisplayFormat` takes the rules added into account.
* **PivotTables:** Those of the workbook are read from the workbook as it is at that moment (`Book.pivots` of `ras_book`). They are made, changed, refreshed and deleted on spreadsheet-core's model of PivotTables (`addPivot` / `editPivot` / `refreshPivot` / `deletePivot`, the same as the `pivot` edits and the others below), written to the cells laid out, headed and sorted as Excel (Japanese) does, and saved in the workbook.
  * `Workbook.PivotCaches()` (`Count`, `Item(number)`, `Create(xlDatabase, source)`, where the source is a range, `"Sheet1!R1C1:R9C3"`, or the name of a table or a defined name) and `PivotCache` (`CreatePivotTable(location, name)`, `Refresh`, `SourceData`, `SourceType`, `Index`), `Worksheet.PivotTables(name | number)` (the collection without an argument: `Count`, `Item`, `Add(PivotCache, location, name)`, `For Each`), `Range.PivotTable` (the PivotTable of the top-left cell; error 1004 without one, as in Excel), and `Workbook.RefreshAll` (refreshes every PivotTable).
  * `PivotTable`: `Name` (assigning it renames the table), `TableRange1` / `TableRange2` (the range without / with the filters), `DataBodyRange`, `Location`, `SourceData` (`Sheet1!R1C1:R9C3`), `PivotFields` / `RowFields` / `ColumnFields` / `PageFields` / `DataFields` / `VisibleFields` / `HiddenFields` (a field by name or number; the collection without an argument), `AddDataField(field, name, function)`, `AddFields(rows, columns, filters, AddToTable)`, `ClearTable`, `RefreshTable`, `PivotCache()`, `RowGrand` / `ColumnGrand`, `RowAxisLayout(xlCompactRow | xlOutlineRow | xlTabularRow)`, `TableStyle2`, and `ManualUpdate` (only remembered: every change is laid out at once).
  * `PivotField`: `Name` / `Caption` (assigning them renames a value field), `SourceName`, `Orientation` (assigning `xlRowField` / `xlColumnField` / `xlPageField` / `xlDataField` / `xlHidden` moves the field; `xlDataField` adds a value field that sums a column of numbers only and counts any other, as Excel does), `Position`, `Function` and `NumberFormat` (of value fields), `Subtotals` (an array of 12, of which only the first, automatic, is modeled), `AutoSort(xlAscending | xlDescending | xlManual)`, `CurrentPage` (the item of a filter; `"(All)"` for all of them), `ClearAllFilters`, `PivotItems` / `VisibleItems` / `HiddenItems`. `PivotItem`: `Name`, `Caption`, `Value`, `Visible` (assigning it shows or hides the item), `Position`.
  * `Range.Clear` / `ClearContents` over the whole of a PivotTable deletes it; over part of one, error 1004 as in Excel. Grouping by dates, calculated fields (`CalculatedFields`), slicers, PivotCharts, `ShowPages` and `PivotFilters` are not there (in a PivotTable read from a file with grouped or calculated fields, those fields cannot be moved).
* **Events:** The `@on` handlers of the project's workbook and its sheets (`objects/ThisWorkbook.ras` and the sheet files; §12.2) are called in response to the program's operations. The order matches the order in which Excel raises them, and has been checked against a real Excel 2021 with `tools/standin-check`. Handlers of `WithEvents` variables that point to the project's workbook, its sheets, or `Application` (§12.2.2) are also called according to the same table. Events of controls on a sheet (§12.2.1) are raised when the program changes a control's value (see "Controls" below) and by operations in the sheet preview's run mode (§14.10.10).
* **Controls:** The sheet's ActiveX controls and form controls are loaded from the project's workbook file (`Book.controls` of `ras_book`), and their state is held while the program runs.
  * An ActiveX control can be referenced as a member of the sheet (`Sheet1.CheckBox1`, `this.TextBox1`), with `OLEObjects(name | number)` (`.Object` is the control), and with `Shapes(name).OLEFormat.Object`. It has `Value`, `Text`, `Caption`, `Enabled`, `Visible`, `LinkedCell`, `ListFillRange`, `GroupName`, `Min`, `Max`, `SmallChange`, `LargeChange`, and, for list and combo boxes, `ListIndex`, `ListCount`, `List(i)`, `AddItem`, `RemoveItem`, and `Clear`. If there is a linked cell (`LinkedCell`), the value reads and writes that cell (writing to the cell does not raise the sheet's `Change`; the same as Excel). The items of a list or combo box are those from the cells of `ListFillRange` or added with `AddItem`. Appearance settings such as `BackColor` and `Locked` only remember the value. The position and size (`Left`, `Top`, `Width`, `Height`, `TopLeftCell`, `BottomRightCell`, `Placement`) can be read and set from the `OLEObject`, the `Shape` and the control itself, and are handled as for the shapes below (from the anchor of the control's mirror in the drawing (`mc:AlternateContent`); a control without one raises error 445).
  * Changing a value raises the control's events, as in Excel (it is not stopped by `Application.EnableEvents`): check boxes, option buttons, and toggle buttons raise `Change` and `Click` (turning on an option button turns off the other option buttons with the same `GroupName`); text boxes raise `Change`; list and combo boxes raise `Change` (and `Click` as well if the selected item changes); spin buttons and scroll bars raise `Change` (clamped to `Min` to `Max`). Assigning the same value raises nothing.
  * Shapes, pictures, text boxes, lines, groups, charts and controls are in `Shapes`, in the workbook's drawing order (the z-order; a control the drawing has no mirror of comes after them). They have `Name`, `Type` (`msoPicture` and so on), `Left`, `Top`, `Width`, `Height`, `TopLeftCell`, `BottomRightCell`, `Placement`, `IncrementLeft`, `IncrementTop`, `Fill.Type` (`msoFillPicture` for a shape filled with a picture), `OnAction`, `Visible`, `TextFrame.Characters().Text`, `GroupItems` (the shapes of a group) and `Delete`.
    * **Names:** As Excel's VBA does, the name Excel gives a shape (saved in the file in Excel's language: "正方形/長方形 1") is returned in English (`Rectangle 1`). Excel's name is the name of the kind of shape and its shape id less one; only then is it English ("正方形/長方形 99", another kind's name, and the names of older versions of Excel ("円/楕円 2", "線吹き出し 2 (枠付き) 117") stay as they are). The names of the kinds come from a table made with Excel 2021 (Japanese). `Shapes(name)` and `GroupItems(name)` find a shape by its English name and by its name in the file.
    * **Position and size:** As Excel does, the drawing anchor (two cells and the offsets in them, one cell and a size, or a position on the sheet and a size) is laid on the column widths and row heights as they are at that moment, in points (at 100%, a pixel is 0.75 pt; column widths become pixels from the digit width of the default font, as in Excel; an offset goes no further than its cell, so a point in a hidden row or column is on its line). A shape in a group is placed from its position in the group's box (the transforms in the file). `Range`'s `Left`, `Top`, `Width` and `Height` are computed the same way.
    * **How it goes with the cells (`Placement`):** by the anchor's `editAs`. An `xlMoveAndSize` (`twoCell`) shape is held by the markers of two cells, and moves and stretches with them when row heights, column widths and visibility change. An `xlMove` (`oneCell`; a `oneCellAnchor` too) shape is held by its top left marker and its size: it moves but keeps its size. An `xlFreeFloating` (`absolute`) shape is held by its position on the sheet and does not move. Assigning `Placement` changes how it is held, where it is.
    * **Cells inserted and deleted:** As in Excel, the markers move: a marker at or after the rows (columns) inserted moves back by their number, one after the rows deleted moves forward, and one in them goes to the start of the first row (column) deleted (offset 0). Cells that are not whole rows or columns move only the shapes whose top left marker is in their columns (rows), and an offset larger than the cell the marker moves to ends at the cell's end (a third of a pixel before it). Only the top left marker of an `xlMove` shape moves; an `xlFreeFloating` shape does not move.
    * `TopLeftCell` and `BottomRightCell` are the cells of the first and last markers (as in Excel, the next cell when the shape ends on a cell border). Without a last marker (the bottom right of an `xlMove` shape, an `xlFreeFloating` shape) and for a shape in a group, they are the cells at the corners.
    * Assigning `Left` and the others (moving and resizing) anchors the shape again where it is put, as its `Placement` says (later changes of row heights and inserted or deleted cells move it as in Excel). The position, the name, the visibility and the macro are saved in the workbook as "Saving" below says.
    * **Adding:** `Shapes.AddShape` (`msoAutoShapeType` 1 to 111), `AddTextbox`, `AddLine`, `AddPicture` (-1 for the width or height: the size by the picture's resolution), `AddFormControl` (an edit box is error 1004, as in Excel) and `OLEObjects.Add` (the ProgID of a Microsoft Forms 2.0 control). They are numbered, named and placed as Excel 2021 does: a shape of the drawing gets the smallest number from 2 the sheet has not had while the program runs (the number of one deleted is not used again), and the English name of its kind with the number less one (`AddPicture`: the number itself). A control gets the next VML number (from 1025, as the notes do); a form control is named with its number in the block of 1024 (`Button 5`), with the name in Excel's language as its text (`ボタン 5`); an ActiveX control gets the smallest free number of its kind (`CommandButton2`), its caption too. Form and ActiveX controls are put on whole pixels, as in Excel. `Placement` is by the kind, as in Excel (shapes, buttons, labels and spinners `xlMoveAndSize`; pictures, the other form controls and ActiveX controls `xlMove`). What is added comes after the other shapes and controls of `Shapes` (before the boxes of the notes). `Delete` deletes shapes and controls alike (`OLEObject.Delete` too).
    * `Rotation` (made 0 or more and less than 360), `IncrementRotation`, `ZOrder` (`msoBringToFront` / `msoSendToBack` / `msoBringForward` / `msoSendBackward`; shapes, charts, form controls and ActiveX controls are in one order), `ZOrderPosition` (the place in `Shapes`), `AutoShapeType` (read), and assigning `TextFrame.Characters().Text` and `TextFrame2.TextRange.Text`. A control's `Rotation` is 0, and assigning it is error -2147024809 as in Excel 2021 (the shape is locked and cannot be rotated); its `IncrementRotation` does nothing.
    * **Saving:** The shapes and controls the program added, deleted and changed (their position and size, name, `Visible`, `OnAction`, rotation, text, `Placement`, text overflow and `AutoSize`, order, and a form control's linked cell, range of items, value and settings such as `Min`) are written into the file when it is saved, as the charts are: as edits of `ras book edit` (`shape`, `picture`, `control`, `activeX`, `object`). They are matched to files Excel 2021 saved after the same changes: form controls are written as Excel 2010 and later save them (`<controls>`, `ctrlProps`, the mirror in the drawing, VML), and the controls of a sheet kept in VML alone are written so too then (Excel does it whenever it saves). The order is that of the anchors of the drawing (with the controls' mirrors; the VML keeps its order). Rotation is `rot` of `a:xfrm`; from 45° to less than 135° and from 225° to less than 315° the anchor is the box with its width and height swapped. A control's position is written on whole pixels, as Excel does (while the program runs it is what was assigned). Hidden is `hidden` of `cNvPr` for a shape and `visibility:hidden` of its VML for a control. A macro is written as it was assigned (`Module1.go`). The changes of the shapes in a group (`GroupItems`: position and size, name, `Visible`, `OnAction`, rotation, text, deletion) are written in the group by `object` edits by the shape's number (as Excel does, the group grows when a shape goes out of it, and it goes with its last shape). The caption (`Caption`) of an ActiveX control and the value of one without a linked cell (on/off of check boxes, option buttons and toggle buttons, the value of text, list and combo boxes, the value of spin buttons and scroll bars) are written into the control's data as `text`, `checked` and `value` of `object` edits. The controls of the file (their VML shapes and mirrors in the drawing) are saved as they were read by the stand-in's workbook (spreadsheet-core).
    * **While the program runs:** The sheet preview's run mode and RAS on web draw the shapes and controls from the file with the edits above made (shapes, pictures, lines, text boxes and controls added, deleted, moved, turned, reordered and hidden are seen then).
  * A form control can be referenced with `Shapes(name)` (`Name`, `Visible`, `OnAction`, `FormControlType`, `ControlFormat`, and the position and size as for shapes). `ControlFormat` has `Value` (for check boxes and option buttons `xlOn` / `xlOff` / `xlMixed`; for lists and drop-downs the number of the selected item; for spin buttons and scroll bars the value), `LinkedCell`, `ListFillRange`, `ListIndex`, `ListCount`, `List`, `AddItem`, `RemoveItem`, `RemoveAllItems`, `Min`, `Max`, `SmallChange`, `LargeChange`, and `Enabled`. The option buttons on a sheet are treated as one group, and the number of the selected button is written to the linked cell. Changing a form control's value does not run a macro (the same as Excel).
  * In `ras test`, the control state is also restored to what the workbook file has, for each test (the positions of shapes and controls and the boxes of notes, when the test changed them, are those of the workbook file again).

  | Program operation | Events (sheet, then workbook) |
  |---|---|
  | Writing a cell's value or formula, `Clear` / `ClearContents`, paste or cut, inserting or deleting cells, sorting, `RemoveDuplicates`, `FillDown` / `FillRight` | `Change` / `SheetChange` (`target` is the changed range) |
  | A formula was recalculated by one of the above operations, a filter, hiding rows, or `Calculate` | `Calculate` / `SheetCalculate` of that sheet (before `Change`) |
  | `Range.Select`, `Application.Goto` | `SelectionChange` / `SheetSelectionChange` |
  | `Worksheet.Activate` / `Select` (when the active sheet changes) | `Deactivate` / `SheetDeactivate` of the previous sheet, `Activate` / `SheetActivate` of the next sheet |
  | `Worksheets.Add` | `NewSheet`, followed by the sheet switch above (`Worksheet.Copy` does not raise `NewSheet`, as in Excel) |
  | `Worksheet.Delete` | `BeforeDelete` of that sheet |
  | `Workbook.Save` / `SaveAs` | `BeforeSave` (setting `cancel` to `true` prevents saving), `AfterSave` |
  | `Workbook.Close` | `BeforeClose` (setting `cancel` to `true` prevents closing) |
  | `Hyperlink.Follow` | After `SelectionChange` and the like from selecting the link target, `FollowHyperlink` / `SheetFollowHyperlink` (`target` is that `Hyperlink`) |
  | `Workbook.Activate` between other workbooks | `Deactivate` / `Activate` |

  * Events are not raised while `Application.EnableEvents` is `False` (including during `fastMode()` / `suspendEvents()`). Handler re-entry prevention (§12.2) is the same as the VBA build, and a write inside a handler does not call that handler again (except with `reentrant: true`).
  * An error not caught by a handler does not stop execution, as with the VBA build's RAS error dialog (`RAS_EventError`). The error and the RAS location are shown in the debug console, and the original statement continues. To stop on an error, enable "Caught Exceptions" in VS Code's breakpoints.
  * `Calculate` is raised for the sheet where a formula was written and for sheets that have formulas depending on the rewritten cells (not for a sheet that has only volatile functions such as `NOW`). When there is a `Calculate` / `SheetCalculate` handler, calculation is performed on the spot each time a cell is rewritten.
  * Raising `FollowHyperlink` from `Hyperlink.Follow` (Excel's documentation describes it for clicking a link, and says it occurs after moving to the link target) has not been checked against a real Excel (`events.links` in `tools/standin-check`).
  * `Workbook.Open`, events caused by user operations (`BeforeDoubleClick` / `BeforeRightClick`, `FollowHyperlink` by a click), window events, and events of other workbooks opened with `Workbooks.Open` are not raised.
* **Files and regular expressions:** `Scripting.FileSystemObject`, `Scripting.Dictionary`, `VBScript.RegExp`, and `ADODB.Stream` use the runtime's JavaScript implementation (§14.10.5). Other COM objects cannot be created (error 429).
* **Calling macros (`Application.Run`):** A function of the project (`Module.proc`, `proc` when it is unambiguous, with the project workbook's `'Book.xlsm'!` in front) is called with the arguments passed by value. When a module of the project has no function of that name, it is error 1004, as in Excel ("Cannot run the macro '…'. …"). Other names are taken as hand-written VBA ("What requires Excel" below).
* **`Application.OnTime`:** The macro asked for (named as for `Run`) is called once its time has come, when the program is idle, as measured with Excel 2021.
  * It is called inside `DoEvents` (including `sleep` / `waitUntil` / `yieldNow`) and after the function that ran has ended (`ras run` and the debug run wait for the times and call them before ending, until none is left). In the run mode of the sheet preview, it is called between what the user does once its time has come, and what it changed is drawn again in the preview (in the book tab of the playground, at the next thing the user does). Not during `Application.Wait`. In tests, what is still asked for at the end of a test is dropped.
  * Those whose time has come are called in the order of their times; among those of the same time, the one asked for last is called first. One whose `LatestTime` has passed is not called.
  * `Schedule:=False` takes back every call asked for with that time and name; when there is none, error 1004.
  * An error of the macro called is handled as one of an event handler (the report of `ras run`, `[test] event-errors` in tests).
* **Another Excel (`CreateObject("Excel.Application")`):** The same program runs in another Node process, which is that Excel. As with another Excel through COM, its workbooks, module variables and `OnTime` calls are its own, and a call waits until it is idle (until the macro it runs has ended).
  * Started, it is as Excel: not shown (`Visible` and `UserControl` are `False`) and without workbooks (`Workbooks.Count` is 0).
  * Opening the project's workbook with `Workbooks.Open` makes the program run in that workbook (`ReadOnly` is `True` when it is opened read-only; the `@on("Workbook.Open")` handlers are called). `Run` calls the project's functions, and the `OnTime` calls asked for are made when it is idle.
  * `Quit` ends its process; later calls give error -2147417848 ("The object invoked has disconnected from its clients"), as in Excel. When the process has failed, -2147023174 ("The RPC server is unavailable"). An Excel that was not quit is ended when the program that started it ends, and that is said.
  * Its user forms (the dialogs of the `dialog` module too) are drawn where the program that started it draws its forms (the panels of a debug run in VS Code), and modal ones are answered there (in Excel too, the forms of an Excel not shown appear on the screen). In a run that cannot show forms (`ras run`, `ras test`), one shown modeless (a progress dialog) goes on, and one shown modal is error 429. The answers of `answerDialog` are given by the program in that Excel (call a function of it that calls `answerDialog` with `Run`: module variables are each Excel's own).
  * Its `MsgBox`, `InputBox`, `GetOpenFilename` and `GetSaveAsFilename` are answered as those of the program that started it (the answers of `ras run`'s `--msgbox` and the like and the run's report, `mockMsgBox` and the like in tests). What it prints with `debug.print` is not shown (in Excel it goes to that Excel's Immediate window); its errors go to the standard error.
  * The objects of this Excel (a `Worksheet`, a `Range`, an instance of a class, a `Dictionary`...) can be passed to the other one (`xl.Run("Module.proc", ws)`). Called there, they work in this Excel (while it is idle: while it waits for a call of the other Excel, in `DoEvents`, after the function that ran has ended). One passed back is the object itself again (`Is` is `True`). As in Excel 2021, the `Application` of a `Worksheet` passed is not the other Excel's `Application`. A structure (`Type`) cannot be passed (error 13).
  * The calls go through files in a temporary folder (a few milliseconds each).
* **`GetObject`:** As measured with Excel 2021.
  * `GetObject(, "Excel.Application")` (`getObject(className: "Excel.Application")` in RAS) is the running Excel: the `Application` of the Excel the program runs in. In an Excel started by `CreateObject("Excel.Application")`, the Excel that started it (in Excel too, the Excel started first is returned). Other classes are error 429.
  * `GetObject("", class)` is `CreateObject(class)` (a new Excel for `Excel.Application`). `GetObject()` is error 13, `GetObject("")` error 5.
  * `GetObject(file)` is the workbook open with that file (looked for in this Excel, then in the other ones). When it is open nowhere, it is opened in this Excel and returned: its window is not shown (`Windows(1).Visible` is `False`) and the active workbook does not change. What is not a workbook's file (`.xlsx`, `.xlsm`, `.xltx`, `.xltm`), a missing file and a folder are error 432. A class given with it starts with `Excel.` (`Excel.Sheet`...).
* **Copying and moving sheets (`Worksheet.Copy` / `Move`, `Sheets(Array(...)).Copy` / `Move`):** As measured with Excel 2021.
  * `Sheets(Array("A", "B"))` (and `Worksheets(...)`) is the group of the sheets the array names by name or number (`Count`, `Item` and `For Each` in the order of the array; a missing sheet is error 9). `Copy` / `Move` put them together where asked in the order of the workbook, not of the array. Within the workbook, the copies' references to each other refer to the copies (`'B (2)'!A1`), and the first copy gets active. `Delete` deletes them one by one; naming all the sheets is error 1004. `Select` activates the first (the stand-in has no selection of several sheets). `Copy` / `Move` of `Worksheets` itself act on all the sheets.
  * A sheet copied within the workbook has the code of the sheet's module (as in Excel): its handlers are called for the copy's events (`Activate`, `Change`…), with `this` the copy and the module's variables the copy's own (starting from the first sheet's values when it was copied). The events of a sheet copied or moved to another workbook are not raised (the sheet modules RAS makes call the project's other modules, so in Excel too they do not compile in that workbook, and the events do not run).
  * Without a destination, a new workbook is made with the sheet alone (named as `Workbooks.Add` names one, `Book1`, `Book2`…, with the theme of the first workbook). With a sheet of another workbook, the sheet goes before or after it. When that workbook has a sheet of the name, the copy is named `Sheet1 (2)`, `Sheet1 (3)`… Its code name is the first `Sheet<n>` free in that workbook.
  * That workbook gets active, and the copy (the sheet moved) its active sheet. No `NewSheet` is raised (as in Excel). In a move, the object of the sheet is the sheet in its new workbook. Moving the only sheet of a workbook closes that workbook, as in Excel (error 445 for the project's workbook). A move that would leave no visible sheet is error 1004, as in Excel.
  * The references of the sheet's formulas, names and charts to the sheet itself refer to the copy. The names local to the sheet become the copy's; of the workbook's names, those that refer to the sheet and those a formula of the workbook uses come too. A name the other workbook has with the same definition is not added; one it has with another definition becomes local to the copy.
  * A table whose name the other workbook has is renamed `<name>_2` and so on, and the copy's formulas follow (Excel numbers it with the workbook's table numbers, `<name>3`). Input rules and conditional formats that refer to other sheets are not copied, as in Excel.
  * A formula of the sheet, or a name it uses, that refers to other sheets of the first workbook becomes an external reference to it, as in Excel (`[src.xlsx]Sheet2!A1`; `[1]Sheet2!A1` and a link part in the file). In a move, the formulas and names left that refer to the sheets moved become external references to the workbook they went to. The formulas keep their values at that time, and the link part keeps the values of the cells they read (a link to a workbook never saved is by its name, `[Book2]`, and follows it to its file when it is saved with `SaveAs`). As in Excel, a formula shows the link by the file name while that workbook is open (`[src.xlsx]C!A1`) and by its full path when it is closed. Excel follows changes of the other workbook while both are open; the stand-in does not (`UpdateLink` reads it again). What refers to a table of other sheets, references through sheets (`Sheet1:Sheet3!A1`), array formulas left by a move that refer to the sheets moved, and sheets whose formulas use links to other workbooks are error 445, saying Excel is required. A name of the workbook that refers to other sheets and that the sheets do not use does not come.
* **What requires Excel:** Hand-written VBA (`Application.Run`), exchanging the clipboard with other applications, copying and moving sheets to another workbook or a new workbook whose references to tables or through sheets would be external references (above), and dialogs (`GetOpenFilename` and the like) give error 445, saying Excel is required. An unimplemented member is error 438.
* **Saving:** The project's workbook and files opened with `Workbooks.Open` are not overwritten. A workbook the program changed is saved to `build/debug/workbooks/<workbook name>` at exit (and on `Save` / `SaveAs` to an opened file), and this is shown in the debug console. Saving is done with spreadsheet-core. The VBA project (including its signature), ActiveX controls, form controls, charts, SmartArt, PivotTables, slicers, and the like are kept, but what spreadsheet-core does not have (the VML of form controls; "What is still missing" in spreadsheet-core's README) is dropped. A workbook without macros is saved as `.xlsx`.
* **Input:** `InputBox` returns the default value (or cancel if there is no default value) and shows this in the debug console. `MsgBox` shows in the debug console and returns `vbOK`, as when COM is unavailable.

#### 14.10.9 Pausing (`debugger` statement)

`debugger;` is a statement that pauses execution at that position if a debugger is attached (the same as TypeScript / JavaScript). It is used to stop where a breakpoint cannot be placed or is hard to place (right after starting a run in the playground, module initialization, tests).

```typescript
export function rebuild() {
    for (let r = 2; r <= last; r++) {
        if (ws.cells(r, 1).value == "") debugger;   // stop only on rows where the cell is empty
        total += ws.cells(r, 2).value;
    }
}
```

* **Syntax:** `debugger` is a keyword and cannot be used as an identifier (the member name `x.debugger` can be used). It can be written only as a statement, and the trailing `;` can be omitted like any other statement. One written at the top level of a module becomes a statement of `Main` (§12.4), like other top-level statements.
* **Debug execution (`ras build --target js`):** The JavaScript `debugger;` is emitted as is (the source map correspondence is the same as for other statements). In VS Code debug execution (js-debug) and the playground's developer tools (§14.10.10), it pauses at that line. In runs where no debugger is attached (`ras run`, `ras test`, the playground without the developer tools open), it does nothing.
* **Pause at the entry point:** Each function the debug run can start (§14.10) gets `if ($rt.breakOnEntry) { $rt.breakOnEntry = false; debugger; }` before the first statement of its body. The source map maps it to the line of that first statement (the function's declaration when the body is empty), so the debugger shows the pause at that line of the `.ras` file. `$rt.breakOnEntry` is set only while the runtime's `run(entry, { breakOnEntry: true })` (environment variable `RAS_BREAK_ON_ENTRY=1` for `ras-main.js`) calls the entry point, and is cleared where it is first passed, so the run pauses only once, at its entry (not on recursive calls or calls from other functions). The playground's debug run (§14.10.10) and `stopOnEntry: true` in VS Code's `launch.json` use it.
* **VBA build:** Nothing is emitted (and no line number for `Erl` is assigned). VBA's `Stop` is not emitted. This is so that the VBE does not open and stop in the user's Excel, leaving no effect on the distributed workbook. It also does not affect the conditions for applying loop fusion and bulk transfer (§8 to §9).
* **Conversion from VBA (`ras vba2ras`):** VBA's `Stop` is still not supported, as before (an error saying it is not converted).

#### 14.10.10 Debugging in the playground (browser developer tools)

The playground (`web/`) runs the output of `ras build --target js` (§14.10.2) in a Web Worker. For the debugger it uses the browser's developer tools (such as Chrome / Edge DevTools) as is, and the playground itself has no debugger (the same policy as §14.10.1).

* **Loading modules:** The runtime (`web/src/runtime/node.ts`) evaluates each module with `//# sourceURL=/project/build/debug/<module>.js` attached. If the source map were resolved relative to the page's URL it would point to a nonexistent location, and the developer tools cannot read files inside the browser (the in-memory `fs`), so the `//# sourceMappingURL=<module>.js.map` at the end of the module is removed, and a map rewritten as follows is attached again as a `data:` URL (`application/json`, base64).
  * `sources` is made into `ras://` URLs of the paths inside `fs` (`../../src/main.ras` → `ras://project/src/main.ras`, and the standard library `ras://stdlib/ras_collections.ras`). This is to make them absolute URLs that do not depend on the page's URL.
  * `sourcesContent` gets the contents of the `.ras` file at that moment (for the standard library, the text in the map is used as is).
  * `mappings` and the rest are not changed. When the runtime converts an exception's location to `.ras` (`Error.prepareStackTrace`), it still reads the `.map` in `fs`, as before.
* **How to use:** In the developer tools' "Sources" panel, the `.ras` files appear under `ras://project/…` below the worker that runs the program (`worker.js`). You can click a line number to set a breakpoint, step, inspect variables, and evaluate expressions in the console. The worker is recreated on every run, but breakpoints are remembered by the file's URL and remain effective in the next run. However, the worker goes away when the run ends, so the `.ras` files are shown only while a run is going on. To set breakpoints, pause the run with the "Debug Run" below, or write `debugger;` (§14.10.9) and run, and it stops at that position.
* **Debug Run:** "Debug Run (Developer Tools)" in the menu next to the Run button shows a dialog asking to open the developer tools, and runs the selected function on OK. With the developer tools open, the run pauses at the first line of that function in its `.ras` file, after the modules are initialized (the pause at the entry point, §14.10.9). While paused, set breakpoints in the `.ras` files and resume (F8). Without the developer tools open, it is the same as a plain run. The debug run passes the environment variable `RAS_BREAK_ON_ENTRY=1` to `ras-main.js`.
* **While paused:** Only the worker stops, and the page (the editor and the workbook view) can still be operated. The worker can be terminated with "Stop".
* **What is shown:** Local variable names are as in RAS (§14.10.1), but values are JavaScript values (the mapping of §14.10.3), and Excel objects appear as objects of the Excel stand-in (§14.10.8).

#### 14.10.10 Run mode of the sheet preview

When the VS Code extension's sheet preview is showing the project's workbook (`workbook` in `ras.toml`), the switch at the right end of the ribbon tabs toggles between **edit mode** and **run mode**. Edit mode edits the workbook file (§14.14). Run mode corresponds to Excel with "Design Mode" turned off, and operations on the sheet raise the program's events.

* When run mode is entered, the extension builds the project (`ras build --target js`) and starts the program on the Excel stand-in (§14.10.8) (`node ras-main.js --serve <dir>`). `Workbook.Open` is raised at startup. The program keeps running until the mode is left, and module variables persist across operations.
* Operations on the sheet and the events raised (in the same order as Excel; the workbook's `Sheet…` events are raised too):

  | Operation | Events |
  |---|---|
  | Clicking a sheet tab | `Deactivate` of the previous sheet, `Activate` of the selected sheet |
  | Selecting a cell, row, or column (for a drag, when released) | `SelectionChange` (not raised for the same selection) |
  | Entering into a cell (Enter, Tab, Ctrl+Enter), deleting with Delete | `Calculate` (the sheet where a formula was recalculated), `Change`. The input is treated the same as an assignment to `Range.Formula` |
  | Double-clicking a cell | `BeforeDoubleClick`. Unless the handler sets `cancel` to `true`, cell editing begins |
  | Right-clicking a cell | `BeforeRightClick`. Unless canceled, the menu opens |
  | Clicking an ActiveX control | `GotFocus` (when the focus moves), `MouseDown`, `MouseUp` (`button` = 1, `shift`, and the position within the control in points), `Click`. When the focus moves to another control or a cell, `LostFocus` |
  | Clicking a shape or form control | The `@on("<name>.Click")` handler. If there is none, the function of the registered macro (`OnAction`) |

* A click also changes the control's state (see "Controls" in §14.10.8; that change raises `Change` and `Click`): check boxes and toggle buttons switch on and off, and option buttons are turned on. A spin button changes the value toward the side that was pressed (up and right increase; `SpinUp` and `SpinDown` are also raised), and a scroll bar changes the value by `SmallChange` with the arrows at the ends and by `LargeChange` before and after the thumb. A list box selects the clicked item. A text box or combo box shows an input field below it (and, for a combo box, the list of items too), and Enter puts the entry into `Text` (`Change`) or makes it the selected item. Form control check boxes, option buttons, lists, drop-downs, spin buttons, and scroll bars also change the value and then run the macro. A disabled control (`Enabled` is `false`) does nothing.
* Control and shape handlers are registered in the sheet module's `controls` in the JavaScript output.
* After every operation, the program writes out the state of the workbook and controls (`controls.json`), and when cells, control states, or the active sheet change, the sheet preview is redrawn with that content (control values, captions, items, and visibility; `ras book view --controls`). The workbook file is not changed (a workbook the program changed is saved to `build/debug/workbooks/` when the mode is left). Returning to edit mode shows the contents of the workbook file.
* In run mode, only entering into and deleting cells, selection, switching sheets, and clicking objects are possible. Edits such as formatting, insertion, deletion, and undo are done by switching to edit mode. Shapes and controls are targets of clicks, and cannot be selected or moved.
* The output of `debug.print` is shown in the "Output" panel (RAS Debug), and `msgBox` in a notification (the stand-in responds with OK). An error not caught by a handler is shown in a notification, and the program continues. Form display is shown in the panel, as in debug execution.
* When the program's source is changed, toggling the mode again rebuilds it.
* The playground's workbook tab also has the same switch (on the project's workbook, in its pre-run view). The program runs the same `ras-main.js --serve` in a Web Worker (the Excel stand-in is the wasm `Book`), the output is shown in the "Run output" tab, and handler errors are shown on the workbook screen. Dialogs such as `msgBox` and forms are shown on screen as in a normal run (default responses when not cross-origin isolated). A workbook the program changed is discarded when the mode is left. Run mode is left when ▶ Run or a test is started, or when the workbook is reloaded.
* Request format (`--serve`): one JSON per line on standard input (`{"id", "op", …}`; `op` is `start`, `run`, `activate`, `select`, `enter`, `doubleClick`, `rightClick`, `control`, or `macro`; `run` runs the macro `entry` (`Module.proc`, or a form's `<Form>.show`), and the answer to `start` has `entries`, the macros that can be run). Responses go to standard output as one JSON line starting with `\u001eRAS ` (`ok`, `error`, `errors` (handler errors), `cancel`, `where` (the active sheet and selection), `rev` (the workbook revision), `controlsRev` (the control state revision)). `control` also takes `action` (`{ index }`, `{ part }`) and `text`, and `macro` also takes `action`. Lines the program printed come before it. Closing standard input ends it.

#### 14.10.11 RAS on web

A page that opens a workbook written with `ras pack --web` (§14.9.7) in a browser where there is no Excel, and runs its macros. It runs on the same WebAssembly as the playground (the compiler and the Excel stand-in), and sends neither the workbook nor the sources anywhere. On the site it is at `app/` of the playground.

* **Home:** before a workbook is opened, the page is as Excel's home: a band with “Create a Blank Workbook” and “Open…”, and under it the workbooks opened lately (those opened or saved with the File System Access API; at most 30, filtered by name) with when they were opened, opened again with a click (the browser may ask to read the file). A blank workbook is `Book1.xlsx` (then `Book2.xlsx`…) with one sheet, and saving it asks where. “Create a Blank Workbook” is also in the ribbon's File menu.
* **Opening:** with “Open…” (Ctrl+O) or by dropping the file. In browsers with the File System Access API, the file opened can be saved over. Opening neither compiles nor runs anything: the workbook is shown with its macros stopped (as Excel's Protected View). The bar at the top of the page (the question about the macros, notes) closes with ×. A workbook dropped on the sheet opens too.
* **As an app:** the page can be installed (a PWA: `app/manifest.webmanifest`). Installed, its window's title bar is drawn by the page, as Excel's (`display_override`: `window-controls-overlay`; the strip of the logo and the workbook's name drags the window, and the system's title bar is not shown). Installed, it opens the system's `.xlsm` and `.xlsx` files (`file_handlers`; a workbook opened this way can be saved over). The service worker keeps the files it loaded (the cache `ras-offline`; the network comes first, so a new build is used at once, and the files of the build before it are dropped), so a page opened once opens and runs macros offline too.
* **A page for each version:** the site keeps, for each earlier minor version, the page of its last release as it was, in `app/<major>.<minor>/app/` (the `ras-web-v<version>.zip` attached to the release; listed in `app/versions.json`). When the minor version of the embedding's `ras` (§14.9.7: the `ras` that wrote it) of a workbook opened is not the latest page's own and the site keeps that version's page, the latest page hands the workbook to that page, which opens it (kept in IndexedDB of the same origin, and opened with `#open=<key>`; the page it is handed to takes it out). That page runs the macros with the compiler and the stand-in of the version that wrote it. The outer format of the embedding (the XML and `format` and `ras` of `manifest.json`) does not change across versions.
* **Enabling the macros:** for a workbook with an embedding, a bar says “Security warning: this workbook has macros”. “Enable macros” compiles the embedded sources (with `workbook` of `ras.toml` set to the workbook opened) and starts the program in the run mode of §14.10.10 (`Workbook.Open` is raised). With “Don't ask again for this workbook”, the browser remembers the `sha256` of the embedding and enables them without asking from then on (it asks again when the sources change). The notes of freshness (§14.9.7) are on the bar too. With compile errors, the workbook stays open without its macros, and the version of `ras` that wrote it, the current one and the errors are shown (writing it again with `ras pack --web` of a newer `ras` fixes it).
* **Shown as Excel is used:** the page is for using the workbook, not for developing it, so hidden sheets have no tabs (as in Excel, “Unhide…” of a tab's context menu shows them again; sheets that are `xlSheetVeryHidden` are never shown). With the focus on the sheet too, Ctrl+S (save), Ctrl+Shift+S (save as), Ctrl+O (open), Alt+F8 (macros) and Alt+F11 (Code) are the page's (not the browser's, which would save the web page). When a macro or an edit changes the workbook, the sheet's page is not made again: the data of the workbook as shown (the `DATA` of `ras book view`) is sent to it, and it draws again only the sheets that changed (a sheet that did not change is sent by its name only). When only the contents and formats of cells changed (cells typed into, formats given to cells, the cells a macro wrote to, and what is calculated from them), only those cells are sent and drawn again (on a sheet with conditional formats, the cells its conditional formats give something else are sent with them; when a cell a chart or a control linked to a cell reads changed, or more than 100,000 cells did, the sheets are drawn again whole). Before the macros are enabled, formats given to cells are put on the workbook kept open, without writing its file again, also when they are given to whole rows, whole columns or the whole sheet (whole rows and columns keep them as the formats of the rows and columns, as Excel does: no cells are made down to the last row or column of the sheet; so are the formats of whole rows and columns cleared. A range that is not whole rows or columns may have up to 500,000 cells, whole rows may be up to 200,000, and up to 2,000,000 of the cells in use may be in the range: past that the file is written again). When the formats changed leave what the cells show as it is (fonts, fills, borders, alignment, protection), what the cells hold is not sent: only four numbers for each cell (its row, its column, the numbers of its style and of its number format; `restyled`), and the page gives the cells it has their looks (up to 2,000,000 cells; when a number format or a cell style changed, the cells are sent). Before the macros are enabled, the height of rows and the width of columns (up to 4,096 rows or columns, none of them hidden; not all the rows or columns at once; up to 200,000 rows fitted to their fonts when cells are given another font) are changed on the workbook kept open too, without writing its file again, and only the sizes of the rows and columns are sent (a sheet with shapes is drawn again whole). So are, before the macros are enabled, cells copied and pasted, Paste Special (but the widths of columns), fills, the fill handle, the formats of a range cleared, and cells merged or taken apart (ranges of up to 20,000 cells, not whole rows or columns): only the cells that changed and the merged cells are sent. Of the edits that write the workbook's file again, those that leave the cells where they are (rows and columns hidden and shown, the filter put on, taken away or given what to show, cells moved, …) send, once the file is written, only the cells that changed and the rows, columns, merged cells and filter of their sheet (the sheet is drawn again whole when more than 100,000 cells changed, or when rows or columns of a sheet with shapes changed their sizes). Cells, rows and columns inserted and deleted, and rows sorted (and their undo and redo; before the macros are enabled and while they run alike), send only that the rows or columns moved (for a sort, their new order): the page moves the cells it has, then is sent only the cells that changed (the formulas moved and the cells whose values the calculation changed; a sort of a range of more than 100,000 cells sends only its formulas too). The objects, data validation and conditional formats are drawn again where they are on the workbook as it moved. When a sheet is drawn again whole, its data is sent to the page as JSON text (`{ name, text }`). The tab of the ribbon, where it was scrolled to, the selection, and a task pane or find that is open stay as they are. When the page is made again (the macros enabled, the mode switched, another workbook), it keeps the tab of the ribbon chosen and where it was scrolled to too (the frame cannot keep them itself: the page keeps them and gives them to the next one).
* **Large sheets:** a sheet is shown up to 100,000 rows × 1,000 columns (`ras book view`: 500 rows × 100 columns). The grid draws only the rows and columns in view, and draws more as far as needed when it is scrolled, when a cell is gone to (the Name Box, Ctrl+arrow keys and the like) and when it is printed.
* **A workbook without an embedding:** a `.xlsx`, and a `.xlsm` without an embedding (or with a damaged one), is opened as a spreadsheet without macros (it can be edited and saved). For a workbook with VBA, the conversion of §14.10.12 (experimental) is made as it is opened, without asking. When it succeeds, the “Security warning” bar is shown, saying that the macros are written in VBA and are converted to RAS to run, with the list of the procedures and statements that cannot run, and “Enable macros” runs the converted project as embedded sources run (the workbook is not rewritten; the result of the conversion is not saved). When it fails or its result does not compile, the page says so and the workbook stays without its macros.
* **Running:** what is done on the sheet, the buttons, the controls and `Application.OnTime` are as in §14.10.10. “Macros…” (Alt+F8) runs a macro chosen from the list of the macros that can be run (`run` of `--serve`). `msgBox`, `inputBox` and user forms are shown by the page (this needs cross-origin isolation; without it the macros cannot be enabled, and the page asks to be reloaded). The output of `debug.print` and the errors of the handlers are shown in the “Output” panel.
* **Editing the code:** an editor that stands for Excel's VBE (`app/editor.html`) edits the embedded sources. It is opened with “Code” on the title bar, View > Code of the ribbon, “Code” of File, or Alt+F11 (with the focus on the sheet too). The editor is shown left of the workbook (as the playground's source and output are; the border is dragged) or in a tab of its own, switched with a button of the editor (the choice is used from then on; when the page is reloaded, the tab of its own that was open connects to it again). It is the playground's editor (completion, hovers, parameter information, problems, the form designer), with the panels “Problems”, “Immediate” (the output of `debug.print` and the errors; the `src/…:line` of an error links to the line) and “VBA” (the VBA written when the workbook is saved). It talks with the page with `postMessage` (`{ rasVbe }`), and the page keeps the sources (each edit is sent to it).
  * “Run” (F5) runs the function at the cursor (a function that can be run, such as an `export function` without arguments), or one chosen from the list when the cursor is in none. Edits not taken yet are taken first (“Taken at once” below). Run here while the macros are not enabled, it enables them. “Debug Run (Developer Tools)” (F8) under the ▼ of “Run” runs the same function so that it pauses at the first statement of the entry point (`debug: true` in the `run` of `--serve`; the `debugger;` the debug build puts in each entry point checks `$rt.breakOnEntry`; it does not pause unless the browser's developer tools are open).
  * **Taken at once:** while the macros are enabled, an edit of the sources (of the VBA project: the RAS it converts to again) takes effect without “Restart Macros”, as in Excel's VBE. A little (0.7 seconds) after the last edit, the page compiles the sources and, without errors, ends the program and starts the new one (`Workbook.Open` is not raised; the module variables start over; the page's workbook stays as it is). While a form is shown or the program waits for an answer of the page (a macro running: a message box, `InputBox`, a file dialog…), it waits, and takes the edits when that is done. With errors, the program as before keeps running, and the editor's state says so (“Macros running (sources before the edits: errors)”); while it waits, it says “Macros running (the edits are taken when done)”.
  * “Restart Macros” (Ctrl+Shift+F5) ends the program, compiles the sources edited again and starts it (`Workbook.Open` is raised again, and the module variables start over). With errors it does not start, and the bar says so.
  * “Save” of a workbook whose sources were edited writes, as `ras pack --web` does, the VBA the sources compile to into the workbook (replacing the modules of the same names as those RAS made) and embeds the sources again (a `.xlsx` is saved as a `.xlsm`). With errors in the sources, it is not saved. A workbook trusted (not asked about) stays trusted once saved.
  * In a workbook without an embedding, “Create Macros” makes `ras.toml` and `src/module1.ras`, and macros are written in RAS (the VBA modules stay as they are). Tests (`test/`) are not embedded, so they cannot be made. The sources converted from VBA (§14.10.12) and an embedding with files that cannot be written here (such as the pictures of forms) are shown read-only (forms in the designer).
  * **The VBA project:** in a workbook whose macros are VBA (it has no embedded RAS sources and has a VBA project), “VBA” and “RAS” above the project switch between the workbook's VBA project and the RAS sources it converts to (§14.10.12; read-only); it starts with VBA, and the one chosen is used from then on. The VBA project is listed as the VBE does (Microsoft Excel Objects, Forms, Modules, Class Modules), and the code of each module (without the `Attribute` lines at its top) can be edited (modules cannot be added, renamed or deleted). The VBA edited is sent to the page as it is edited, which converts the workbook's VBA again (`convertVba` given the code of the modules edited) and takes the RAS it becomes as the sources of the macros (not converted yet, this converts it). While a VBA module is open, the panel below is “RAS” (what the module converts to; the function the procedure at the cursor became is selected). Statements and procedures that cannot be converted are warnings on their lines of the VBA. “Run” (F5) runs the function the procedure at the cursor became. The source maps of the debug build put the lines of the RAS converted on the lines of the VBA (`lines` of the modules of `convertVba`: for each line of the RAS, the line of the VBA it was converted from; a position on a line of the VBA is after its indentation; lines with no VBA line, such as the `import`s and the helpers the conversion adds, stay on the RAS). The developer tools show the VBA modules in their sources as `ras://VBAProject/<module name>.bas` (`.cls` for classes and documents, `.frm` for forms), and stepping, breakpoints and the places of errors are on the lines of the VBA. The `src/…:line` of an error in “Immediate” links to the VBA module and its line too. “Save” writes the code of the modules edited into the workbook's VBA (`writeVba`; the `Attribute` lines, the designs of forms and the other modules stay; no sources are embedded).
  * **Editing the VBA:** the edits of a VBA module are answered by the compiler's `vbalang` (`VbaAnalysis` of the wasm, given the code of all the modules of the project and the controls of its forms and sheets). The types are those of the bundled type definitions (`*.d.ras`: the VBA, Excel, Office, MSForms, Scripting… libraries), with the names as the type libraries spell them; the declarations of the project are read from the code of its modules (statements being written too).
    * Completion: after a `.`, the members (properties, methods) of the type of the expression before it (names, members, calls with arguments, default members `Worksheets("a")`, the object of a `With`); a document module is a `Worksheet` or the `Workbook`, a form a `UserForm` with its controls, class and standard modules have their `Public` declarations. The type of a variable is that of its `Dim … As`; without one, or `Variant` or `Object`, that of the expression last `Set` (or assigned) into it before the cursor; else that of the elements of what its `For Each` goes over (`CreateObject("ProgID")` is of the type of the ProgID, §14.10.8). While a name is written: the parameters, variables and labels of the procedure, the module's declarations and the `Public` ones of the other standard modules, the names of the modules, the functions, objects and constants of the libraries; at the start of a statement the keywords and the skeletons of blocks (`If … Then … End If`…), in an expression the keywords of operators and values. After `As`, `New`, `Implements`: the types; after `Exit`, `End`, `Option`, `On Error`…: the keywords that follow; after `GoTo`, `Resume`: the labels; after `CreateObject("`: the ProgIDs. In the arguments of a call, the named arguments (`Title:=`) and, when the argument is of an enum, its values (also right of `=` or `<>` whose left side is of an enum). Opened without a word (after a space, `(`, `,`, `=`), only the values of an enum, the keywords that follow and the types. Nothing in comments and strings.
    * Hovers show the declaration as VBA writes it (`Function Cells([Row], [Col]) As Range`; optional arguments in `[ ]`) with its description. The parameter information is shown in parentheses and in calls without them (`MsgBox "a", `, `rng.Copy Destination:=`). F12 and Ctrl+click go to the declaration of a procedure, variable, constant, type, enum or label of the project.
    * When the cursor leaves a line, the keywords and names of the line are spelled as VBA spells them (the keywords, the names of the libraries, the declarations of the project), strings and comments aside. Lines are indented as in the VBE (one level per block; the `Case`s of a `Select Case` one level in, their statements two; a line continued with ` _` one level deeper). Enter at the end of a line that opens a block (`Sub`, `Function`, `Property`, `If … Then`, `For`, `Do`, `While`, `With`, `Select Case`, `Type`, `Enum`) not closed adds the line that closes it (`End Sub`, `Next`…; and `()` after the name of a procedure without `(`). Procedures and blocks can be folded. The highlighting tells keywords, types, names declared, the functions of VBA, the objects of the libraries, constants (names starting with `vb`, `xl`, `mso`…), numbers (`&H` and date literals too), labels and lines such as `#If`.
* **The ribbon:** the tabs of the workbook's ribbon (`customUI`, the `ribbon.xml` of §12.5) are added after Excel's, and the groups written in a built-in tab by its `idMso` (`TabHome`, `TabInsert`, `TabPageLayoutExcel`, `TabFormulas`, `TabData`, `TabReview`, `TabView`) are added to that tab (`startFromScratch` hides the built-in tabs). The controls drawn are `button`, `toggleButton`, `checkBox`, `labelControl`, `separator`, `box`, `buttonGroup`, `menu` (`menuSeparator`), `splitButton`, `dropDown`, `comboBox`, `editBox`, `gallery` and `dialogBoxLauncher`. Once the macros are enabled, the callbacks are called by the `ribbon` request of `--serve`: `onLoad` first (given an `Office.IRibbonUI`, which `ribbonUI()` gives too), the values of `getLabel`, `getEnabled`, `getVisible`, `getPressed`, `getScreentip`, `getSupertip`, `getText`, `getShowLabel`, `getSelectedItemIndex`, `getSelectedItemID`, `getItemCount`, `getItemLabel` and `getItemID`, `onAction` for a click (with whether it is pressed for a toggle button and a check box, the item's ID and index for a drop-down and a gallery) and `onChange` for what is typed into a box. The page keeps the values, and calls them all again when the program calls `Invalidate` or `InvalidateControl`. `ActivateTab` shows the tab. Before the macros are enabled, the controls are drawn as the XML says, and a click says that the macros are not enabled.
* **Keys:** a key `Application.OnKey` was given (`"^m"`, `"+{F2}"`, `"~"`…) pressed on the sheet runs its macro (`key` of `--serve`; a key given `""` does nothing). Not while a cell is edited. It comes before the page's own keys such as Ctrl+S (as in Excel).
* **Paths:** the paths the program sees are Windows paths, as in Excel (`C:\project\Book.xlsm`, `C:\files\report.xlsx`, `\` between). The page keeps the files under POSIX paths (`/project/Book.xlsm`) and takes a path from the program in either form (the drive is ignored). In the program's world `process.platform` is `win32` and `path` is Windows'.
* **Files:** `Application.GetOpenFilename` and `FileDialog` (open, file picker) show a dialog “The macro wants to open a file”, whose “Choose…” opens the browser's file chooser (the browser lets a file be chosen only on a click of the user). The files chosen are put in `C:\files`, whose paths are the answer (an array with `MultiSelect`; another folder than `ThisWorkbook.Path`); their bytes are handed from the page to the worker in parts when the program reads them (read synchronously on the dialogs' shared buffer). A folder picker of `FileDialog` lets the user choose a folder of theirs with “Choose a folder” (`showDirectoryPicker`, or `webkitdirectory` in a browser without it): the files in it and in its subfolders are put in `C:\files\<folder name>`, whose path is the answer (read when they are read, as above). `GetSaveAsFilename` and `FileDialog` (save as) ask for a name and answer `C:\files\<name>`. The files the program writes (`SaveAs`, `SaveCopyAs`, `fs`, `Open … For Output`…; not under `C:\tmp`) can be downloaded from Files, “Files the macros made”. Those written under a folder chosen with `showDirectoryPicker` (`mode: "readwrite"`: the browser asks for the permission to edit it) are written into it after each request (at each break of the program's work), in the order written (`app/folders.ts`; subfolders are made; deleting and renaming are not done there). When the permission has gone, they are not written (told), and stay to be downloaded. The folder chosen last is remembered in IndexedDB (`ras-web-folders`) and can be chosen in the next folder dialog as “Choose the last folder (name)” (the permission asked on that click when it is not kept). In the app installed (PWA), Chrome can keep the permission to edit it (“Allow on every visit”), so it is used again without asking; one written under a name chosen to save as is downloaded at once. The program's `ThisWorkbook.Save` writes over the file where it can. Where it cannot (the page was not given a file it can write), the workbook stays unsaved, with neither a download nor a dialog, and the user is told that “Save” keeps it.
* **Opening other workbooks (`app/links.ts`, `openTab`):** A tab shows one workbook. A cell's hyperlink to a workbook file (`C:\files\…`, `file:`, or a path relative to the workbook) opens it in RAS on web in another tab, with the place of the link selected. The files chosen in the page, those the program wrote and those of the last folder while its permission is kept are opened at once; for others a dialog asks for access to the file (from the last folder, the workbook opened lately, or a file chosen). Likewise, a workbook the user chose that the program leaves open when it ends (`Workbooks.Open`; not one it closed, or whose window is hidden) is opened in another tab, as Excel shows its window; one the program changed is opened as changed (unsaved). When a tab already has the file, that tab is brought to the front instead (reading the file again there when it changed; another tab is opened when that one has unsaved edits the program was not given). When the browser does not let the page open a tab or bring one to the front (too long after a click), a bar with a button “Open” or “Show” is shown for a workbook the program opened, and a dialog for a link.
* **Giving corrected files again (`renewals`):** When the user starts a macro (a button, a key, the ribbon, “Run”), the workbooks the program read that changed since are given to it again: one edited in its tab as that tab has it, saved or not; one saved in Excel or elsewhere, read again from its file. A workbook the program still has open keeps its objects, with the new contents; one the program changed and did not save is left as it is. A file can be read again where the browser gives a handle to it (Chrome, Edge); elsewhere the user is told to choose it again. When the same file is chosen again, the workbook open is used as it is, and read again when the file changed.
* **Another Excel:** `CreateObject("Excel.Application")` (§14.10.8) starts another worker that runs the same program with `--excel-instance`. A worker that waits cannot start a worker of its own, so the page starts it (`startExcel`; `endExcel` on `Quit`). It shares the files of the worker that started it, as Excels see the same files on Windows: the other Excel's worker asks that worker for every file but those of its own program (the debug build), with synchronous calls on shared memory (`runtime/channel.ts`, `runtime/sharedfs.ts`). The starting worker answers while it waits (`pause`, `Application.Wait`, `DoEvents`, waiting for a dialog of the page) and while it is idle. The calls between the Excels (through files, §14.10.8) go through these shared files too. The other Excel's forms and message boxes are shown by the page of the one that started it; its `debug.print` is not shown and its errors go to Output.
* **Printing:** the print preview of “File” (Ctrl+P) shows the pages as the page setup makes them, one at a time, and “Print” hands them to the browser's print dialog (the paper size is given with `@page`). The program's `Worksheet.PrintOut` hands the sheet's pages to the browser's print dialog (`From` and `To` are the range of pages; `Preview:=True` shows the print preview first), and `Worksheet.PrintPreview` shows the print preview (both show the sheet first; sheets of the project's workbook only). In the debug run and tests without Excel (§14.10.8), the sheet that would be printed is written to the output (`[PrintOut] Book.xlsx!Sheet1`) and nothing else is done.
* **Editing:** once the macros are enabled, the workbook the program has (the stand-in's `Book`) is the only one, and every edit of the page is made on it. The program does not stop, and its module variables stay.
  * Cells typed into or cleared (with one text for all of them) are typed in on the stand-in (`enter` of `--serve`): `Change` is raised. The workbook's file is not written (it is made from the workbook the program has when it is saved, for “the other edits” below, and when nothing is done for a while).
  * Formats given to cells (also to whole rows, whole columns and the whole sheet, and the formats of whole rows and columns cleared; ranges as large as before the macros are enabled, “Shown as Excel is used” above) are given to the workbook the program has. No `Change` is raised (as in Excel). The page is sent only the cells that changed, as before the macros are enabled (`restyled` for formats that leave what the cells show as it is).
  * The other edits (pastes, fills, the formats of a range cleared, rows and columns inserted and deleted, sorts, sheets added and renamed, shapes moved…) are made, as `ras book edit` makes them, on the workbook's file as it is now (the program's cells, with what the stand-in does not write, such as the shapes and the VBA project, copied from the file), which the program reads again (`reload` of `--serve`). The workbook and sheet objects the program holds stay the same (the sheets are matched by their names, else their code names). Edits that change the contents of cells (pastes, values pasted, fills, autofills, moves, inserts and deletes, sorts, duplicates removed, text to columns) raise `Change` for the cells they changed (once a sheet).
  * Undo and redo put the cells back with the contents and formats they had, for what was typed and the formats given to cells, and read the workbook's file of before the edit again for the other edits (no `Change` in either case). When the macros change the workbook (a macro run, a button clicked, the handler of an event other than `Change`, `Application.OnTime`), the steps to undo are cleared (as in Excel). They are cleared too when a `Change` handler raised by typing writes to other cells than those typed into (as in Excel; what a handler writes to the cells typed into is undone with the typing). What the `Change` handlers of the other edits changed is undone with the edit. Enabling the macros, and the program ending or stopping, clear the steps as well.
  * The switch at the right end of the ribbon becomes **Design** and **Run**. The program keeps running in both; they differ only in what a click on a shape, a button or a control does (as Excel's design mode): in run mode it runs their macros and events, in design mode it selects them to move them. Cells typed into raise `Change` in both.
  * When the program ends or stops, the page goes on editing the workbook as it is then, with the macros stopped.
* **Saving:** “Save” (Ctrl+S; Ctrl+Shift+S saves as) saves the workbook as it is now (while running, the one the program has). Where the file cannot be saved over, it is downloaded. The VBA project (`vbaProject.bin`), the ribbon (`customUI`) and the embedding of the file, and the shapes, form controls and ActiveX controls of its sheets (the sheets' `<drawing>`, `<legacyDrawing>` and `<controls>` and the parts they refer to, where the sheet the stand-in wrote has none), are copied into the file saved (the stand-in writes a workbook without them). The VBA signature is not copied. Before closing the page, or opening another workbook, with unsaved changes, the page asks.
* **Security:** it runs the code of other people's workbooks, so: only the JavaScript the compiler makes from the embedded sources runs, and no JavaScript is put in the workbook. The run time's lookup of members by name (members of `any` values, `CallByName`) passes only the names of the stand-in, of RAS classes and of structures: `constructor`, `__proto__`, `prototype` and the members JavaScript's `Object` and `Function` give are out of reach. The service worker (`sw.js`) gives the worker the program runs in a Content-Security-Policy that stops the network (`fetch`, `XMLHttpRequest`, `WebSocket`) and loading other scripts. The frame of the sheets is a `sandbox` that does not reach the page's storage. All the page keeps in the browser is the hashes of the workbooks it does not ask about. The files chosen are handed to the worker without opening its network (its `connect-src` stays `'none'`).
* **Limitations:** The images of the ribbon (`imageMso`, `image`, `getImage`) are not drawn: every button has the same mark. A `dynamicMenu` (`getContent`) does not open. The hand-written VBA of a workbook with an embedding does not run (for the VBA of a workbook without one, see §14.10.12). `PrintOut` and `PrintPreview` of `Range`, `Workbook` and `Sheets` are not there (error 438). The pages of the versions are kept from the releases made after this was added (the releases before it have no zip of the page).

#### 14.10.12 Running the VBA of a workbook as it is (experimental)

The macros of a workbook that was not written with `ras pack --web` (one with VBA only, without RAS sources) run without Excel by joining the conversion of VBA to RAS (§14.7.1) to that of RAS to JavaScript (§14.10). `ras run --vba <workbook>` (§14.13) and RAS on web (§14.10.11) use it. Unlike the take-over (§14.7.1), nobody corrects the result, and nothing is written into the workbook or a project.

* **What becomes what:** a standard module becomes `src/<Name>.ras`, a class module a `class` in `src/<Name>.ras`, the module of a sheet or of `ThisWorkbook` `objects/<CodeName>.ras`, a user form `forms/<Name>.form.json` and its code-behind. `ras.toml` is made with `workbook` set to the file name of the workbook, `target.codepage` to the code page of the VBA project, and `target.vba-run = true`. A module without code is not converted. A standard or class module whose name cannot be the name of a RAS module (`mod_Util`) is not converted (the result says so).
* **A statement that cannot be converted:** the take-over turns the whole procedure with it into a `vba` block (§14.7.4); here only that statement becomes a statement that raises a run-time error (`throw new Error("The VBA `…` could not be converted and cannot run (reason)")`), and the rest of the procedure is converted. What precedes the statement runs. The lines of the VBA stay above it as a `// VBA: reason` comment.
* **A procedure that does not compile:** the converted files are type-checked together; a procedure that still has errors after the type-based rewrites of the take-over (§14.7.4) becomes a `vba` block (calling it raises a run-time error). What cannot be a `vba` block (a method of a class, a `Property`) gets a body that only raises the error. A procedure that calls a `Declare`d function is not made a `vba` block: the call raises the error.
* **The result:** the converted files, and for each module what became of it (the procedures converted, those with statements that could not be converted with the statements and reasons, the procedures that cannot run, and what could not be converted among the declarations). When compile errors remain outside the procedures (in the declarations), nothing can run (the errors are shown).
* **Limits:** the pictures of forms are not shown. Members the Excel stand-in (§14.10.8) does not have, `Declare`d DLL functions and COM objects the stand-in has no replacement for (§14.10.5) raise run-time errors. `AddressOf`, `LSet` between user-defined types and the like are statements that cannot be converted. `Class_Terminate` is called only in the cases below (references are not counted). The differences in semantics (§14.10.5) are those of the debug run.
* **What blocks cannot say (the state machine):** a procedure with statements the import cannot turn into blocks (§14.7.3: a `GoTo` into a block, a `GoTo` to a line number, `GoSub` / `Return`, `On n GoTo` / `On n GoSub`, `Resume` / `Resume Next`, an `On Error` of no fixed form) gets a body that is a state machine. Its statements are the `case`s (states) of a `switch`; a jump stores the number of a state and starts the loop again (`pc = 3; continue flow;`).

  ```typescript
  let pc: int = 0;
  flow: while (true) {
      switch (pc) {
          case 0:
              n = n + 1;
              if (!(n < 3)) {
                  pc = 1;
                  continue flow;
              }
              pc = 0;
              continue flow;
          case 1:
              debug.print(n);
      }
      break;
  }
  ```

  * An `If` / `Select Case` / `For` / `Do` / `With` that a jump concerns is taken apart into conditional jumps (one that no jump concerns stays a block inside one state). `For Each` takes the elements into an array first and goes through it by index (changing the collection meanwhile does not change the elements gone through). `Dim` and `Const`, and variables without `Dim` (`any`), are declared at the top of the procedure.
  * `GoSub` pushes the number of the state to come back to and jumps; `Return` pops it and goes there. `On n GoTo a, b` jumps to `a` when `n` is 1, to `b` when it is 2, and goes on with the next statement otherwise.
  * A procedure with `On Error` or `Resume` has one state for each statement (the number of the state tells which statement failed), and its `switch` stands in a `try`. The `catch` goes on with the next state while `On Error Resume Next` is in effect; while `On Error GoTo <label>` is, it remembers the state that failed and jumps to the state of the handler. Otherwise, and for an error while a handler runs, the error goes on to the caller. `Resume` jumps to the remembered state, `Resume Next` to the one after it, `Resume <label>` to that of the label. `On Error GoTo 0` takes the handler away, and `On Error GoTo -1` ends the handler that is running. An `If` whose condition raised an error goes into its `Then` part, as in VBA.
  * `Err.Number` / `Err.Description` / `Err.Source` tell the error caught (in a run on JavaScript, `err` takes the error a `catch (e)` caught and that of a statement that failed inside `try { … } catch { resume; }`; `err.clear()`, `On Error` and `Resume` clear it).
* **When `Err` is cleared:** as in VBA, by an `On Error` statement, by `Resume` (a `Resume <label>` turned into a block included), and by `Exit Sub` / `Exit Function` / `Exit Property` in a handler.
* **`Debug.Print`:** written as VBA writes it (a call of `vbaDebugPrint` of `src/RasVbaPrint.ras`, a module added to the converted project). A number has the space of its sign before it (`-` when negative) and a space after it (`Debug.Print 5` writes ` 5 `), a date a space after it; a Boolean is `True` / `False`, `Null` `Null`, `Empty` nothing, an error value `エラー 2042`. `;` puts nothing between its items; `,` and `Tab` without its argument go to the next column of 14 characters (counted in characters), `Spc(n)` writes n spaces, `Tab(n)` goes to column n (on the next line when the line is past it). A `Debug.Print` that ends with `;` or `,` leaves its line open: the next `Debug.Print` goes on with it. Checked against what `Print #` of Excel 2021 (Japanese) writes.
* **`End`:** ends the whole program (`vbaEnd()`, a function only projects with `target.vba-run` have). No `On Error` handler, nor `On Error Resume Next`, takes it: it goes back to what called the program from outside (`ras run`, the list of macros, an event, a button of a form, `OnTime`), which ends without an error. As in VBA, the variables of the modules go back to their first values, the forms close without `QueryClose` and `Terminate`, and the next macro initialises the project again.
* **A module without `Option Explicit`:** a name nothing declares (one the type check does not find) is a variable of each procedure that writes it (a `Variant`, `Empty` at first). Not a name written as a call, nor one written like a constant of a library (`xlUp`, `msoBarPopup` …).
* **`Option Compare Text`:** the comparisons of strings of the module (`=`, `<>`, `<`, `>`, `<=`, `>=`, `Select Case`, `Like`) and `InStr`, `InStrRev`, `StrComp`, `Replace`, `Split` and `Filter` without their compare compare as text (all of them do, as checked in Excel 2021). Text comparison, as in Japanese Excel, does not tell upper from lower case, full from half width, nor hiragana from katakana (`vbTextCompare` too). The other modules are not affected.
* **Parts of Office and MSForms:** `MSForms.DataObject` (`CreateObject("new:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")` / `New MSForms.DataObject`: `SetText`, `GetText`, `GetFormat`, `Clear`; `PutInClipboard` and `GetFromClipboard` use a clipboard of the run), `UserForms` (the forms loaded, from 0), `Application.CommandBars` (menus and their buttons made and kept, never shown; `ShowPopup` does nothing; a button's `Execute` runs its `OnAction`) and the constants `msoBarPopup`, `msoControlButton` and the like.
* **Values joined with `&`:** a value whose type shows at run time (a `Variant`, a member of an `Object`) becomes the string VBA's `&` makes of it (a Boolean `True` / `False`, `Null` nothing; `vbaText`).
* **`Class_Terminate`:** for a local variable of a procedure that is set only to `New` or `Nothing` and used only through its members (`x.Foo`), `With x`, `Is` and `TypeOf` (given to nothing else, assigned to nothing), `Class_Terminate` is called when VBA's count of references would call it (`vbaTerminate()`): at `Set x = Nothing`, when another `New` takes its place (after the new object's `Class_Initialize`), and at the end of the procedure (when an error leaves it too). `With New C` calls it at `End With`. `End` does not call it. An object given to anything else, or put in a variable of the module, an array or a `Collection`, is not ended. Checked against Excel 2021 (`vba/Lifetimes.bas`).
* **`Optional ByRef`:** the `ras.toml` of the converted project says `target.vba-run = true` (meant for the projects `ras run --vba` makes, which only run on JavaScript), which allows an optional `byref` argument (`E0154` in RAS). An argument left out is a value of the procedure's own (its default value, or the default value of its type), and what the procedure assigns to it is dropped (as in VBA).
* **Names the conversion makes up:** VBA does not tell names apart by case, and the VBE spells a name one way in the whole project. A name the conversion makes up (`result`, the variable of a function's result; `onWindowResize`, the handler of `Workbook_WindowResize`; `arrayBase1` …) is spelled as the VBA of the project spells it (`Result`, if it has one), and is never a public name of another module in another case (no `E0430`).
* **As VBA does:** `Integer` (and `%`) becomes `short` (`TypeName` is `Integer`; past 32767 it overflows). `\` rounds both sides as `CLng` does before it divides (`9.9 \ 2` is 5; `Mod` and `\` of two Booleans compute with -1 / 0 and give an `Integer`). `Eqv` and `Imp` are `==` and `!a || b` of Booleans, bitwise of numbers. The end and the step of a `For` are evaluated once, before the loop. `Erl` is 0 (procedures without line numbers), `Error` / `Error$` without an argument is `Err.Description`, `Error(n)` the message of the error n. `Err` used as a value is its `Number`.
* **Checked against Excel:** the VBA of `tools/standin-check/vba` is run in Excel and with `ras run --vba`, and the results are compared, to the spaces of the lines. The known difference is the type of number literals (a small integer is an `Integer` in VBA, a `Long` in the run of RAS). LibreOffice's VBA compatibility tests (`basic/qa/vba_tests`, a `doUnitTest` for each function) are run in Excel 2021 and with `ras run --vba` too, and compared (`tools/standin-check/lo`; 2026-12-19: of the 91 that run in Excel, 86 give what Excel gives).
* **Conditional compilation:** `#If … #ElseIf … #Else … #End If` and `#Const` are decided as 64-bit Excel for Windows decides them (`VBA7`, `Win64` and `Win32` are true, `Mac` and `Win16` false, a name that is not defined 0). The lines not chosen are not converted.

### 14.11 User forms (`forms/`)

User form designs (control layout and properties) are managed as text and written into the workbook without starting Excel. Existing forms in a workbook can also be extracted. The design format, the generation process, and the reading of designer storage are ports of the FormSpec and its pure Go implementation from [xlflow](https://github.com/harumiWeb/xlflow) (MIT License, Copyright (c) 2026 harumiWeb) (`crates/ras-form`).

#### 14.11.1 Files

| File | Contents |
|---|---|
| `forms/<Name>.form.json` | The design. FormSpec (schemaVersion 1; a JSON format based on xlflow's FormSpec). The file name must match `form.name` |
| `forms/<Name>.ras` | The code-behind. Written in RAS and compiled into the form's code module (§14.11.2). If absent, the form is treated as having no code |
| `forms/assets/` etc. | Images for `Image` controls (BMP / JPEG / PNG / GIF / WebP / TIFF / ICO). The location is arbitrary; FormSpec refers to them by a path relative to the project root |

```json
{
  "schemaVersion": 1,
  "kind": "ras.userform",
  "basis": "designer",
  "form": { "name": "frmInput", "caption": "Input", "width": 240, "height": 180 },
  "controls": [
    { "id": "logo", "name": "imgLogo", "type": "Image", "left": 12, "top": 12, "width": 32, "height": 32, "picture": { "path": "forms/assets/logo.bmp" } },
    { "id": "kind", "name": "cboKind", "type": "ComboBox", "left": 56, "top": 12, "list": ["Normal", "Rush"], "selectedIndex": 0 },
    { "id": "name", "name": "txtName", "type": "TextBox", "left": 12, "top": 56, "width": 150, "height": 18, "controlTipText": "Name" },
    { "id": "ok", "name": "btnOK", "type": "CommandButton", "caption": "OK", "left": 12, "top": 84 }
  ]
}
```

* `kind` is `ras.userform`.
* Coordinates and sizes are in points, relative to the parent container. `form.width` / `form.height` are the client area (MS-OFORMS `DisplayedSize`). Whole-point values that do not give a whole number of pixels at 96 DPI (such as 340pt = 453⅓ px; multiples of 3 always give whole pixels) are rounded to the nearest pixel when written, just as the VBE saves them at 100% display scaling. MSForms places controls using the ratio of the client area's pixel count to `DisplayedSize`, so a fractional value would shift controls by one pixel. Other values (such as 349.2pt = 582 px at 120 DPI, imported from a workbook saved at a different scaling) are written as is.
* `controls` is a flat array; nesting is expressed with `parentId`. The containers are `Frame`, `MultiPage` (children can only be `Page`), and `Page` (the parent can only be `MultiPage`). The tabs of a `TabStrip` are written in the `tabs` array.
* Built-in controls: `Label`, `TextBox`, `ComboBox`, `ListBox`, `CommandButton`, `CheckBox`, `OptionButton`, `ToggleButton`, `SpinButton`, `ScrollBar`, `Image`, `Frame`, `MultiPage`, `Page`, `TabStrip`. RAS-specific ones are `ProgressBar` (written as a combination of labels; §14.11.13) and `FilePicker` (a text box and button pair; §14.11.14).
* The details of the common properties (`left` / `top` / `width` / `height` / `tabIndex` / `zIndex` / `enabled` / `visible`), the per-type properties (`caption` / `text` / `value` / `selectedIndex` / `tabs`, etc.), and the appearance properties (`font` / `foreColor` / `backColor` / `textAlign` / `borderStyle` / `pictureAlignment` / `pictureSizeMode`), along with which controls they apply to, follow xlflow's [UserForm Specification](https://harumiweb.github.io/xlflow/reference/userform-spec). Colors are written as `{ "kind": "rgb", "value": "#203040" }`, `{ "kind": "system", "value": "buttonFace" }`, or `{ "kind": "ole", "value": "0x8000000F" }`.
* The validation result codes are `UFY001` (JSON syntax) and `UFV001` to `UFV028` (`UFV024` is for the progress bar (§14.11.13), `UFV025` for the file picker (§14.11.14), `UFV026` for anchors (§14.11.16), `UFV027` for the form's minimum and maximum size (§14.11.17), and `UFV028` for placeholders (§14.11.18)). Messages are in Japanese. `UFV022` (warning) means that the `height` of a single-line `TextBox` / `ComboBox` is too small for one line of the font. MSForms does not enlarge the field to fit the font, so in Excel the text is clipped and a line is left at the edge. The required height is the height of one line, derived from the font size and type (MS UI Gothic is 1x, Meiryo UI is 1.33x, Meiryo is 1.6x, and so on), plus 5.25pt (4.5pt for the border and padding, and one more pixel so that Excel does not take the line for overflowing and draw a line along the bottom edge while text is being typed (IME composition)), rounded up to a whole pixel (0.75pt). If no font is specified, it is computed as MS UI Gothic 9pt. The designer automatically enlarges a field to this height when an edit changes its height or font. `UFV023` (warning) means that `borderStyle` 1 (Single) and a non-zero `specialEffect` were both written. MSForms draws only one edge, and in the VBE setting one resets the other (setting Single makes it flat; setting a 3D effect removes the border). When writing, `borderStyle` takes priority and `specialEffect` is set to 0. When only one of them is written, the result matches the VBE: a control with a Single border is written flat, and an `Image` with `specialEffect` written (new ones have a Single border) is written with no border.

Differences from xlflow's FormSpec (RAS supports a wider range):

| Item | Handling in RAS |
|---|---|
| `tag` / `controlTipText` | Available on all controls (in xlflow, written in `properties` for everything except `Page`) |
| `anchor` | RAS-specific. The edges at which a control keeps its distance when the parent is resized (§14.11.16) |
| `form.resizable` / `form.minimumWidth` / `form.minimumHeight` / `form.maximumWidth` / `form.maximumHeight` | RAS-specific. Whether the user can resize the form, and the minimum and maximum inner size (§14.11.17) |
| `placeholder` of `TextBox` | RAS-specific. A hint shown in gray in an empty box (§14.11.18) |
| `list` / `selectedIndex` of `ComboBox` / `ListBox` | Written to the workbook (§14.11.5). In xlflow, used only to record retrieved values |
| Control properties | Single-valued properties can be written with the same values as the VBA properties of the same name (the name with a lowercase first letter). In xlflow these are `unsupported`.<br>- `TextBox`: `locked`, `multiLine`, `wordWrap`, `autoSize`, `passwordChar`, `scrollBars`, `maxLength`, `enterKeyBehavior`, `tabKeyBehavior`, `enterFieldBehavior`, `autoTab`, `autoWordSelect`, `hideSelection`, `selectionMargin`, `integralHeight`, `dragBehavior`, `imeMode`, `backStyle`, `specialEffect`, `borderColor`<br>- `ComboBox`: `style` (0: DropDownCombo, 2: DropDownList), `showDropButtonWhen`, `dropButtonStyle`, `listRows`, `listWidth`, `listStyle`, `matchEntry`, `matchRequired`, the editing properties such as `locked`, `maxLength`, and `autoSize`, `imeMode`, `backStyle`, `specialEffect`, `borderColor`<br>- `ListBox`: `multiSelect`, `listStyle`, `matchEntry`, `locked`, `integralHeight`, `imeMode`, `specialEffect`, `borderColor`<br>- Columns of `ComboBox` / `ListBox`: `columnCount` (-1 means all columns of the item), `columnWidths` (the width of each column, separated by `;`, as in `"72 pt;;1 in"`; units are pt (the default), in, and cm; an empty field and -1 mean automatic; written in the order of MS-OFORMS `MorphDataColumnInfo`, from the last column, as Excel does), `boundColumn`, `textColumn`, `columnHeads`<br>- `CommandButton`: `default`, `cancel`, `takeFocusOnClick`, `locked`, `wordWrap`, `autoSize`, `backStyle`<br>- `CheckBox` / `OptionButton` / `ToggleButton`: `tripleState`, `locked`, `wordWrap`, `autoSize`, `backStyle`; for `CheckBox` / `OptionButton`, `alignment` and `specialEffect` (0 or 2); for `OptionButton`, `groupName`<br>- `Label`: `wordWrap`, `autoSize`, `backStyle`, `specialEffect`, `borderColor`<br>- `SpinButton` / `ScrollBar`: `min`, `max`, `smallChange`, `orientation`, `delay`; for `ScrollBar`, `largeChange` and `proportionalThumb`. `value` must lie between `min` and `max`. A disabled one (`enabled: false`) is written with its arrows disabled too (`PrevEnabled` / `NextEnabled` set to 0), as Excel does<br>- `Image`: `specialEffect`, `borderColor`<br>- `Frame`: `specialEffect`, `borderColor`, `cycle`<br>- `TabStrip` / `MultiPage`: `style` (0: Tabs, 1: Buttons, 2: None), `tabOrientation`, `multiRow`, `tabFixedWidth`, `tabFixedHeight` (for `MultiPage`, written to the hidden `TabStrip` inside it)<br>- All except `Image`, `Frame`, `TabStrip`, and `Page`: `mousePointer`. Controls that receive focus: `tabStop`<br>- Controls that hold a value (`TextBox`, `ComboBox`, `ListBox`, `CheckBox`, `OptionButton`, `ToggleButton`, `SpinButton`, `ScrollBar`): `controlSource` (the cell the value is linked to; `"Sheet1!B2"`); for `ComboBox` / `ListBox`, `rowSource` (the cell range the items are read from; `"Sheet1!A2:A10"`; cannot be combined with `list`). These two are written to the control's site (`OleSiteConcrete`)<br>Lengths (`listWidth`, `tabFixedWidth`, `tabFixedHeight`) are in points, `borderColor` is a color, and `passwordChar` is a one-character string |
| Properties not written | Written with the same values as when a control is created in Excel (`ComboBox` always shows the drop button and has `matchEntry` 1; `ListBox` has `matchEntry` 0 and a scroll bar; `Frame` has `specialEffect` 3; `CheckBox` / `OptionButton` / `ToggleButton` have `backColor` `buttonFace` and `foreColor` `buttonText`; `ToggleButton` is center-aligned; controls with text use the default font under "Fonts" below; and so on). xlflow writes `ComboBox` and `ListBox` with the MS-OFORMS defaults (no drop button, `matchEntry` 2). When importing (`ras form pull`), only values that differ from these are written out |
| `value` of `CheckBox` / `OptionButton` / `ToggleButton` | In addition to `true` / `false` (`"True"` / `"False"`, and 0 / 1 / -1 are also accepted), the indeterminate state (VBA `Null`) can be written as `"Null"`. `tripleState` is written to the MS-OFORMS `MultiSelect` field, as Excel saves it (the specification does not document where it is stored) |
| Form properties | In `form`, properties of the VBA UserForm of the same name can be written with the same values.<br>- Written to the designer block (the `VBFrame` stream; [MS-OVBA] 2.3.5): `startUpPosition` (0: Manual, 1: CenterOwner (default), 2: CenterScreen, 3: WindowsDefault), `showModal`, `tag` (up to 130 characters), `helpContextId`, `rightToLeft`, `whatsThisButton`, `whatsThisHelp`. Booleans are written as VBABOOL (`0` / `-1`)<br>- Written to the form record (the `f` stream): `enabled` (`false` also writes `Enabled = 0` in the designer block), `borderColor`, `cycle`, `mousePointer`, `specialEffect`, `zoom` (10 to 400), `drawBuffer`, `scrollBars`, `keepScrollBarsVisible` (0: None, 1: Horizontal, 2: Vertical, 3: Both (default)), `scrollWidth` / `scrollHeight` (in points; 0 means the size of the form), `scrollLeft` / `scrollTop`<br>When importing (`ras form pull`), only values that differ from a new form are written out. Properties with no line in the designer block are not written out (for `StartUpPosition`, the VBE writes no line when it is 0 (Manual), so a missing line is written out as 0). `Left` / `Top` (`ClientLeft` / `ClientTop`) are not handled because the size of the window frame varies by environment |
| Fonts | For controls with no `font`, the system UI font at 10pt is written: with `target.codepage` 932 Yu Gothic UI 10pt (`charset` 128, `pitchAndFamily` 2), otherwise Segoe UI 10pt (`charset` 0). This is what the VS Code designer and the playground make controls with, not the MS UI Gothic 9pt (Tahoma 8pt in English) the VBE saves for new controls (which in Excel 365 looks unlike the rest of the text). Forms and `Frame`s with no `font` get the same font (controls put with `Controls.Add` at run time take the font of the form or frame they are put in). For a form or a frame, only the items written in `font` are written, and the rest are MSForms' defaults. For a control, items written in `font` replace the default font; items not written are left as they are (the same as changing only `Font.Name` from VBA). With this default a one-line `TextBox`, `ComboBox` or `filePicker` needs a height of at least 18.75pt, so one with no height is made 18.75pt high (the `filePicker` button is 9pt even with no font). On import, a font identical to this default (of a form, a frame or a control) is not written out. `font.pitchAndFamily` (0 to 255; the Windows `lfPitchAndFamily`) can be written. 0 means it is not saved, and on import an unsaved font is written out as 0 (it does not appear in the designer's font editing). Bold, italic, underline, and strikethrough are written with `CFE_AUTOCOLOR` (`0x40000000`) added to the effects, as the VBE does when they are set from VBA (without it, MSForms draws the text slightly differently). Also, for a disabled (`enabled: false`) `Label`, `TextBox`, `CommandButton`, `ComboBox`, `CheckBox`, `OptionButton`, or `ToggleButton`, `CFE_DISABLED` / `CFE_AUTOCOLOR` (`0x40002000` in `FontEffects`; the setting that draws text in a muted color) is written to the font effects, as Excel does. xlflow writes neither |
| Pictures and mouse icons | `picture` can be written on `Image`, and also on `Label`, `CommandButton`, `CheckBox`, `OptionButton`, and `ToggleButton` (a picture beside the caption; the position is `picturePosition`: 0 LeftTop to 12 Center, default 7 AboveCenter), on `Frame` and `Page` (background; `pictureAlignment`, `pictureSizeMode`, `pictureTiling`), and on the form (`form.picture`, `form.pictureAlignment`, etc.). `mouseIcon` can be written on controls that have `mousePointer`, and on the form, and is the pointer used when `mousePointer` is 99 (Custom). Both are specified with `{ "path": … }` / `{ "remove": true }`, as in "Pictures" below. In xlflow, only `picture` of `Image` is supported |

**Pictures (`picture`) and mouse icons (`mouseIcon`)**

* `"picture": { "path": "forms/assets/logo.bmp" }` specifies an image file. The path is relative to the project root (the folder containing `ras.toml`); paths outside the root (`..`, absolute paths, drive specifications) are not allowed.
* The supported formats are BMP, JPEG, PNG, GIF, WebP, TIFF, and ICO. A file can be up to 16 MiB. The format is determined by the file contents, not the extension. Metafiles (WMF / EMF) cannot be used.
* Only two forms are embedded in the designer storage as they are, the ones xlflow has confirmed on a real Excel that MS-Forms can read: BMP (a 40-byte `BITMAPINFOHEADER`, 24-bit or 32-bit, uncompressed) and JPEG. Files in these forms are embedded as a `StdPicture` with their contents unchanged (up to 16 million pixels).
* Other images (PNG, GIF, WebP, TIFF, ICO, and BMPs such as 8-bit, RLE-compressed, or V4 / V5 header ones) are decoded on every write and converted to a 24-bit BMP before embedding. The original file is not modified, and `picture.path` can keep pointing to the original file.
  * Transparent areas are composited over the `Image`'s `backColor` (BMP has no transparency). When `backColor` is a system color, the Windows default color is used (`buttonFace` is `#F0F0F0`); when it is unspecified, `buttonFace` is assumed.
  * For an animated GIF the first frame is used; for an ICO with multiple images the largest is used.
  * The converted BMP can be up to 16 MiB (roughly 5.5 million pixels). A larger image is an error (make it smaller, or use JPEG).
  * The same file and the same background color always produce the same BMP (so the design hash does not change).
* The original file is not needed to open the workbook.
* `"picture": { "remove": true }` means no picture (the same as not writing `picture`).
* A control's picture is written to the `Picture` of its record (`StreamData` of `MorphData` / `CommandButton` / `Label`); the background of a `Frame`, `Page`, or form is written after the font (`TextProps`) in each `f` stream. `pictureTiling` is represented by a `FormPropMask` bit (24) that has no value.
* `mouseIcon` accepts icon (ICO) and cursor (CUR) files, which are embedded as a `StdPicture` without conversion ([MS-OFORMS] 2.4.13 says a `StdPicture` can hold an icon). BMP / JPEG, which MS-Forms can hold as they are, are also accepted, without conversion. For the form and for `Frame` / `Page`, it is written before the font in the `f` stream.

#### 14.11.2 Code-behind (`forms/<Name>.ras`)

Code such as the form's event handling is written in RAS. The compiler parses `forms/<Name>.ras` together with the modules in `src/` and outputs it as the **form's code module**, not as a standard module (`ras build` does not write it to `build/`; `ras pack` / `ras sync` write it to the workbook together with the designer storage).

```typescript
// forms/frmInput.ras
let count = 0;
/** Whether the form was closed with OK (readable and writable from other modules as `frmInput.accepted`). */
export let accepted = false;

@on("UserForm.Initialize")
function init() {
    this.caption = `Input (${count})`;
}

@on("btnOK.Click")
function ok() {
    if (this.txtName.text == "") {
        msgBox("Please enter a name");
        this.txtName.setFocus();
        return;
    }
    count++;
    accepted = true;
    this.hide();
}

@on("txtName.Exit")
function leave(cancel: MSForms.ReturnBoolean) {
    cancel.value = this.txtName.text.length > 20;
}

@on("UserForm.QueryClose")
function closing(byref cancel: short, closeMode: short) {
    if (closeMode == vbFormControlMenu) cancel = 1;
}

/** The entered name (callable from other modules as `frmInput.enteredName()`). */
export function enteredName(): string {
    return this.txtName.text;
}
```

* **`this`:** Inside functions in the code-behind, `this` represents the form (VBA's `Me`). Its type is the form-name type, which has the members of `MSForms.UserForm` (`caption`, `hide()`, `controls`, and so on) and the controls from the `.form.json`. Refer to a control as `this.<control name>`; its type is a built-in control type such as `MSForms.TextBox` (`ProgressBar` / `FilePicker` are the bundled classes of the same name (§14.11.13, §14.11.14), and custom controls are `object`). A member that the form does not have is an error (`E0202`).
* **Type definitions:** The Microsoft Forms 2.0 types (`MSForms.UserForm`, `MSForms.Control`, each control, event argument types such as `MSForms.ReturnBoolean`, and the `fm…` enums), `load` / `unload` / `loadPicture`, and constants such as `vbModeless` / `vbFormControlMenu` are bundled (`stdlib/msforms.d.ras`). Names are spelled in camelCase, as in the other type definitions (§15.3.1). In the generated VBA they are declared with the namespace, as in `MSForms.TextBox`.
* **Events:** A function with `@on("<control name>.<event>")` receives the event. The form's own events are `UserForm.<event>` (`Initialize`, `Activate`, `QueryClose`, `Terminate`, etc.). The compiler generates event procedures with the same declarations as the VBE (`Private Sub btnOK_Click()`, `Private Sub txtName_Exit(ByVal Cancel As MSForms.ReturnBoolean)`, and so on) in the form's code module, and calls the handler from them. The events and arguments follow the list xlflow collected in the VBE (shared with the VS Code extension).
  * As with document module events (§12.2), multiple handlers can be written for the same event (called in declaration order), and an event that the handler itself fires during its execution is ignored (this can be lifted with `@on("…", { reentrant: true })`). An error not caught by a handler is shown in the RAS error dialog.
  * A handler receives arguments from the start of the event's argument list, in order, and may omit trailing ones. For a `ByVal` object argument (such as `MSForms.ReturnBoolean`), assign to `value` to return the result. To modify a `ByRef` numeric argument such as `Cancel` of `QueryClose`, declare it as `byref cancel: short` (`short` is used for `Integer` to match the type of the event procedure's declaration).
  * Errors: no such control (`E0613`), an event the control does not have (`E0611`; page events are received on the parent `MultiPage`), too many arguments (`E0612`), an argument of a type that does not fit (`E0301`), and a function name equal to the generated event procedure name (`btnOK_Click`) (`E0614`).
* **Variables:** Top-level `let` / `const` become the form's module variables (`Private`). Initial values are set at the start of `UserForm_Initialize` (generated even when there is no `Initialize` handler). They are held per form instance.
* **Instances and return values:** If you write `function constructor(...)`, you can create an instance with arguments using `new frmInput(...)`, and receive the value of `this.close(value)` from `showModal()` (§14.11.9).
* **Exporting:** `export function` becomes a `Public` member of the form, callable from other modules through the form's default instance, as in `frmInput.enteredName()`. The form name is a global usable from anywhere (the default instance), used as in `frmInput.show()`. Functions that are not exported are `Private`. Code-behind functions do not become macro entry points (and are not wrapped as in §12.4).
* **Exported variables (`export let`):** `export let accepted = false;` becomes a `Public` variable of the form's module, readable and writable from other modules as a member of the form (`frmInput.accepted` for the default instance, `f.accepted` for an instance created with `new`; inside the code-behind, either `accepted` or `this.accepted` works). The value is held per instance, and the initial value is set at the start of `UserForm_Initialize`, like other variables. The type annotation can be omitted (it is inferred from the initial value). Names that cannot be used as VBA identifiers get a `_` appended in the output, as with standard-module variables (`name` → `name_`).
  * `export const` cannot be written (a VBA object module cannot have `Public Const`; `E0630`). Array variables (other than `any[]`) and struct variables also cannot be `export`ed (they cannot be made public either; `E0643`). Export a function that returns the value instead.
  * A name equal to a control or an exported function (case-insensitive) cannot be used (`E0101`). A variable that is not `export`ed cannot be referenced from other modules (`E0202`).
* **`WithEvents`:** Events of a top-level variable can be received with `@on("<variable name>.<event>")` (§12.2.2).
* **Handlers attached at run time:** To attach the same handling to many controls, attach it in the `Initialize` handler, as in `this.controls.on("Change", (c) => …)`, `[this.txtA, this.txtB].on("Change", …)`, or `this.btnOK.on("Click", …)` (§12.2.3). They are detached when the form closes.
* **What cannot be written (`E0630`, `E0632`):** top-level statements, classes, interfaces, structs, `declare module`, `export`ed constants, enums, and type aliases, `@macro` / `@init` / `@udf` / `@ribbon`, and extension methods. Put anything to be shared in a module in `src/` and `import` it (code-behind can `import`, but code-behind cannot be `import`ed).
* A `forms/<Name>.ras` without a `.form.json` is an error (`E0631`).
* Debug runs (§14.10) show the form in a VS Code panel and run the code-behind (§14.10.7). Showing and running the form in Excel itself is "Run in Excel" (§14.11.8).

#### 14.11.3 Commands

| Command | Behavior |
|---|---|
| `ras form new <Name>` | Creates `forms/<Name>.form.json` (240×180, caption = name, no controls) and `forms/<Name>.ras` with example usage shown in comments. Does nothing if they already exist |
| `ras form check` | Compiles the project, validates all forms, and goes as far as the same generation as writing to the workbook. Exit code 1 if there are errors |
| `ras form pull [<Name>…] [--book <file>] [--force]` | Extracts the forms in the workbook into `forms/`. Code is converted to RAS (§14.11.6) |
| `ras check` / `ras build` | Validate the forms together with the RAS sources (including code-behind) (`ras build` does not output forms to `build/`) |
| `ras pack` | Writes all forms (designer storage and code modules) to the workbook together with the RAS-managed modules |
| `ras sync` | Applies the forms to the workbook open in Excel, together with the RAS-managed modules (§14.11.7) |
| `ras watch` | Also watches changes in `forms/` (if the workbook is open, `ras sync`; if closed, the same write as `ras pack`) |

#### 14.11.4 Writing (`ras pack`)

1. The designer storage (`<Name>/f`, `o`, `\x01CompObj`, `\x03VBFrame`, the per-container `i<ID>/` substorages, and the `x` of `MultiPage`) is generated from scratch from the FormSpec. Automated tests confirm that reading back a generated form and writing it again yields the same designer storage (`crates/ras-form/tests/fixtures.rs`), and that for every property the written value can be read back (the tests in `crates/ras-form/src/scalars.rs`). `tools/excel-check` is used to compare against a real Excel.
2. The code module `VBA/<Name>` is created. A new form gets a form attribute header containing `VB_Base = "0{GUID}{GUID}"` (two new GUIDs); for an existing form, the header is kept and only the code is replaced.
3. The first line of the code is the marker line `' RAS-FORM forms/<Name>.form.json design=<hash> code=<hash>`, which indicates that the form was generated by RAS. `design` is the hash of the designer storage and `code` is the hash of the code that follows (16 hex digits); live sync uses them to decide whether anything changed (§14.11.7). After the marker come the compiled code-behind and, if needed, generated code (§14.11.5).
4. A `BaseClass=<Name>` line is added to the `PROJECT` stream, and a reference to the Microsoft Forms 2.0 Object Library (`MSForms`) is added to the `dir` stream if it is missing.
5. If a form of the same name already exists, its designer storage is replaced entirely. If neither the design nor the code has changed, it is treated as "no change".
6. In the following cases it is an error and nothing is written: the name equals a RAS module, a non-form module of the same name exists, or a form of the same name without a marker (created in the VBE) exists (`--overwrite` allows replacing it).

`ras unpack` does not extract forms with a marker into `vba/`. A form removed from `forms/` is not deleted from the workbook (delete it in the VBE).

#### 14.11.5 List items (`list` / `selectedIndex`)

MS-Forms does not save the items of a `ComboBox` / `ListBox` in the designer storage (even if you `AddItem` at design time, they disappear when you save and reopen the workbook). So `list` and `selectedIndex` are output into the code module as code that runs when the form is loaded.

```vb
' RAS-FORM forms/frmInput.form.json design=… code=…
Option Explicit
Option Compare Binary

Private Sub init()
    Me.txtName.Text = ""
End Sub

Private Sub UserForm_Initialize()
    RAS_FormInit '--- RAS ---
    On Error GoTo RAS_OnError
    init
    Exit Sub
RAS_OnError:
    RAS_EventError "frmInput.UserForm_Initialize", Err.Number, Err.Source, Err.Description
End Sub
'--- RAS BEGIN ---
Private Sub RAS_FormInit()
    With Me.cboKind
        .AddItem "Normal"
        .AddItem "Rush"
        .ListIndex = 0
    End With
End Sub
'--- RAS END ---
```

* An item of `list` is a string, or an array of strings, one per column (1 to 10 columns; `["001", "Yamada"]`). For an item with multiple columns, the first column is set with `AddItem` and the rest with `.List(.ListCount - 1, <column>) = …` (MSForms can set up to 10 columns with `AddItem` / `List` on a list not linked to cells). The number and width of the displayed columns are specified with `columnCount` / `columnWidths`.
* The procedure `RAS_FormInit` that sets the items is generated in the RAS-managed area at the end of the module (enclosed by `'--- RAS BEGIN ---` / `'--- RAS END ---`). It is placed after the declarations, so it does not interfere with the code-behind's `Option Explicit` or module-level declarations.
* If the code-behind has no `UserForm_Initialize`, a `UserForm_Initialize` that only calls `RAS_FormInit` is also generated in the managed area.
* If the compiled code has a `UserForm_Initialize` (generated when there is an `@on("UserForm.Initialize")` handler or variable initialization), a single line `RAS_FormInit '--- RAS ---` is inserted at its start.
* `selectedIndex` is `-1` (no selection) or an index within the range of `list`. A control with no `list` can only have `-1` (`UFV020`).
* `list` cannot be written for a control with `rowSource` specified (`UFV021`), because MSForms refuses `AddItem` on a list that reads its items from a cell range.
* In item strings, control characters and characters that cannot be represented in the code page are output as `ChrW(n)`.
* In the code-behind, you cannot write a procedure named `RAS_FormInit` or the marker lines of the managed area (error).

#### 14.11.6 Extraction (`ras form pull`)

Reads the forms of the workbook (the saved file) and writes `forms/<Name>.form.json`, `forms/<Name>.ras`, and image files. Excel is not used. Use it when moving a form created in the VBE under `forms/` management, or when re-importing a form whose design was fixed in the VBE.

* If no name is given, all forms in the workbook are targeted. A form for which files of the same name already exist in `forms/` is not written out (`--force` replaces them).
* **Design:** The designer storage is read and turned into a FormSpec (a port of xlflow's projection, extended to import the properties the generating side can write). `Tag` / `ControlTipText` (`tag` / `controlTipText`) and `GroupName`, `MaxLength`, `BorderColor` (`properties`) are imported too. The results of reading forms saved by Excel (`crates/ras-form/tests/data`) are verified in `crates/ras-form/tests/snapshot.rs`. A control with no saved caption gets `caption: ""`, and if the form's caption is not in the form record, the `Caption` in the designer block (`VBFrame`) is used.
* **Images:** Control and form pictures (those saved as BMP / JPEG) are written to `forms/assets/<Name>.<control name>.bmp|jpg` (for the form's own, `forms/assets/<Name>.bmp|jpg`) and referenced by `picture.path`. Mouse icons are written to `forms/assets/<Name>[.<control name>].mouseIcon.ico|cur` and referenced by `mouseIcon.path`. Excel saves a loaded JPEG as a BMP too, so extracted images are often BMPs. Images converted at write time (such as PNG) also come out as the converted BMP when extracted.
* **Code:** The VBA from the code module, minus the `Attribute` lines, is converted to RAS and written to `forms/<Name>.ras` (see below). For a form written by RAS, the marker line, the RAS-managed area, and the inserted `RAS_FormInit` call are removed before conversion.
  * For a form written by RAS (it has a marker line) when `forms/<Name>.ras` already exists, the code-behind is not rewritten (the code was compiled from that file). Only the design is re-imported. Edits to the code in the VBE are not imported.
* **VBA to RAS conversion:** The syntax is rewritten into RAS (`ras_compiler::vba2ras`).
  * An event procedure `<control>_<event>` becomes a function with `@on("<control>.<event>")` (named like `btnOKClick`), `Me` becomes `this`, and a control reference becomes `this.<control name>`. `.value` is added for controls used through their default member (`txtName = "x"`, `If chkAll Then`) and for arguments such as `MSForms.ReturnBoolean` (`Cancel = True`).
  * Host functions and members use RAS spelling (`MsgBox` → `msgBox`, `.ListIndex` → `.listIndex`), and types become RAS types (`Long` → `int`, `Integer` → `int` (`short` for event arguments), `Range` → `Excel.Range`, `TextBox` → `MSForms.TextBox`).
  * `&` concatenation becomes a template literal, `/` becomes real division (`as double` is added for two integers), `=` / `<>` become `==` / `!=`, and `And` / `Or` / `Not` become `&&` / `||` / `!` (`&` / `|` / `~` for numeric operations).
  * `If` / `Select Case` (turned into an `if` chain) / `For` / `For Each` / `Do … Loop` / `While … Wend` / `With` (the target is repeated, or put in a temporary `const`) / `Exit` are converted. `On Error Resume Next` … `On Error GoTo 0` becomes `try { … } catch { resume; }`, and `On Error GoTo <label>` … `Exit Sub` / `<label>:` … becomes `try { … } catch (e) { … }` (`Err.Number` / `Err.Description` in the handler become `e.code` / `e.description`). A handler that goes back to the cleanup with `Resume <label>` (`Done:` … `Exit Sub` / `<label>:` … `Resume Done`) has what starts at `Done:` placed after the `try` (an error in the cleanup no longer goes to the handler). Without `Exit Sub`, where the statements after the label run without an error as well, they follow a `try { … } catch (e) { }`. A handler that is `Resume Next` alone becomes `try { … } catch { resume; }`. A loop with conditions on both sides (`Do While a … Loop Until b`) becomes `while (a) { … if (b) { break; } }`.
  * The return value of a `Function` (`FunctionName = value`) becomes a `return` or a local variable `result`. Because `ByVal` is the default for arguments, an argument without `ByVal` becomes `byref` only if it is assigned to inside the procedure.
  * For code of a form written by RAS (when extracting into a project with no `.ras`), generated event procedures are turned back into `@on`, and variable initialization (`RAS_ModInit`) is turned back into initial values. Line numbers (for `Erl`) are dropped.
  * `Property` becomes accessors (`get` / `set`; §3.6), `ParamArray` becomes variadic arguments (§3.5), `Like` becomes `like(…)`, `Null` becomes `dbNull`, `Empty` becomes `null`, a `Static` variable becomes a file-level variable named after the procedure, and a `Public` variable becomes `export let`. Arrays keep their declared lower bound, so they become `any` (`Dim a()` → `dynamicArray()`, `ReDim` → `redim` / `redimPreserve`, `a(i, j)` → `a[i, j]`, `Erase` → `erase`; §4.6). Assignment to a property that takes arguments (`lst.Selected(i) = True`) is written as is (§3.6.3). `.value` is added where a `Range` is assigned to, as in `Cells(…) = x`. When the right-hand side of an assignment without `Set` might be an object, it is wrapped in `letValue(…)` (§14.7.4).
  * A `GoTo` becomes a block when it stands in the same list of statements as its label (inside a block of that list included). To a label further down (`GoTo Finally` … `Finally:`): the statements from the first `GoTo` to the label become a labeled `toFinally: do { … } while (false);` and the `GoTo` a `break toFinally;`. To a label further up (`Again:` … `GoTo Again`): the statements from the label to the last `GoTo` become `againAgain: while (true) { … break; }` and the `GoTo` a `continue againAgain;`. To the label that ends the body of a loop (`GoTo NextRow` … `NextRow:` / `Next`): `continue;`. An `Exit For` / `Exit Do` across such a block, or across a loop of the other kind, gives its loop a label (`loop1:`) and becomes `break loop1;`. A `GoTo` into a block, `GoTo`s whose ranges cross, `GoSub` / `Return`, `On … GoTo`, `Resume` / `Resume Next` and an `On Error` that fits none of the forms above cannot be converted (the run of §14.10.12 makes a state machine of them).
  * `Debug.Print a; b` is joined into one string (`;` as it is, `,` a tab, `Spc(n)` n spaces, `Tab(n)` a tab; the spaces VBA puts around numbers are not added; the run of §14.10.12 writes as VBA does); a date literal becomes `dateSerial(…)` / `timeSerial(…)` (`#1/2/2024#` is month/day/year); `Stop` becomes `debugger;`, `TypeOf x Is T` `x instanceof T`, `x!Name` `x["Name"]`, and `LSet s = x` / `RSet s = x` an expression of `left` / `right` and `space` (not `LSet` between user-defined types). In a module with `Option Base 1`, an array declared or `ReDim`med without its lower bound, and what `Array(…)` gives in a standard module, start at 1 (`Array(…)` becomes a function added to the file, `arrayBase1(…)`). A variable of a standard module that is an array with a size (`Private a(1 To 8) As String`) is initialised by a function that sets its bounds (`let a: string[] = a_init();`). `Mid(s, i, n) = x` becomes an expression using `left` / `mid`. A `Dim` inside a block becomes a declaration at the top of the procedure (because VBA variables are scoped to the whole procedure). An `Attribute Foo.VB_Description = …` line in a procedure (an attribute of the procedure, which the code pane does not show) is skipped.
  * What cannot be converted (a `GoTo` into a block, `GoSub`, `End`, `Option Compare Text`, user-defined types of sheets and forms, `Declare`, conditional compilation, custom events, and so on) is left as the original line in a `// TODO(VBA): <reason>` comment, and a warning (file and line) is shown in the command output. The converted result does not always compile as it is. Check it with `ras check` and fix it. In an import through sync (§14.7.1), such code is imported as VBA in a `vba` block, and type-based rewriting is also applied (§14.7.4).
* **List items:** They are not saved in the workbook, so they cannot be extracted. When `--force` replaces an existing `.form.json`, the `list` / `selectedIndex` of a `ComboBox` / `ListBox` of the same name and the `picture.path` of images are carried over from the existing file (for the image, only if converting the file at that path by the same rules as at write time yields the same result as the workbook's image; a form that specified PNG or the like keeps pointing to the PNG even after re-import).
* **What cannot be imported:** Properties that FormSpec cannot represent (`helpContextId`, `accelerator`, `scrollBars` of `Frame`, and so on) have their names recorded in `unsupported` for each control, and a warning is shown in the command output. The font contents (`textProps`) are not reported if they are only things that come back identical when written back (each `font` item, the `pitchAndFamily` the VBE saves, the `CFE_AUTOCOLOR` added to bold and so on, the muted-color setting of disabled controls, and the centered `CommandButton`). These become their default values when written back from `forms/`. Non-built-in controls (ActiveX) are recorded as `type: "Control"` and cannot be generated. Images other than BMP / JPEG / icons (such as metafiles) cannot be extracted, and `picture` (`mouseIcon`) remains in `unsupported` (in this case the form cannot be generated until you write a replacement image or `{ "remove": true }`).
* Extraction alone does not change the workbook. To replace a form created in the VBE with the contents of `forms/`, run `ras pack --overwrite` (or `ras sync --overwrite`).
* Forms not in `forms/` are also imported and replaced by the same conversion during sync (`ras sync`, `ras pack`, etc.; §14.7.1).

#### 14.11.7 Live sync (`ras sync`, `ras watch`, the VS Code language server)

When the workbook is open in Excel, forms are applied in the same sync as the modules of §14.6 (Windows only).

| State | Behavior |
|---|---|
| The workbook has no such form | Import it (create) |
| The marker line is the same | Do nothing |
| `design` is the same but `code` differs | Rewrite only the code in the `CodeModule` |
| `design` differs | Re-import the form (update) |
| A form of the same name without a marker (created in the VBE) | Error. If overwriting is specified, it is re-imported. A form imported by sync (§14.7.1) is re-imported |

* **Import:** The form is written to a temporary folder as a `.frm` (designer block, attributes, code) and a `.frx` (a compound file containing a 24-byte header and the designer storage), and loaded with `VBComponents.Import`. The contents of the `.frx` are the same as the designer storage that `ras pack` writes.
* **Re-import:** The existing form is renamed to a temporary name (such as `RasOld1`), then the new form is imported, and the old form is deleted after the whole sync succeeds. If it fails midway, the new form is deleted and the old form's name is restored (the all-or-nothing behavior of §14.6).
* **Loaded forms:** A form to be re-imported and a form whose code is to be rewritten are closed before writing. The designer window open in the VBE is closed, and loaded instances (a form merely hidden with `Hide`, or one shown modelessly) are `Unload`ed (because the VBE cannot rename a loaded form). `Unload` adds a temporary standard module (`RAS_SyncUnload`) to the project, runs it with `Application.Run`, and deletes it afterwards. The form's `QueryClose` / `Terminate` handlers are executed. If any form cancels closing in `QueryClose`, nothing is written and it is an error.
* **Deciding on changes:** The VBE reformats and retains code, so the retained code cannot be compared with the code that was written. The decision uses the hash recorded in the marker line.
* Editing a form's design or code directly in the VBE does not change the marker line, so the edit stays until `forms/` next changes (drift detection is not performed). To keep design edits made in the VBE, save the workbook and import them into `forms/` with `ras form pull --force` (code edits are not imported; §14.11.6).
* Nothing is written while a macro is running or in break mode (§14.6). Re-importing a form resets that form's instances and the project's state.

#### 14.11.8 Running in Excel

"Run in Excel" in VS Code (the CodeLens at the top of a form's code-behind, the button in the designer's title bar, and the command "Run Form in Excel"; Windows only) syncs to the workbook (§14.11.7) and then shows the form in Excel itself.

* `Application.Run` cannot call procedures in a form's code module, and `VBA.UserForms` can only be used from code inside the project. So when the project has forms, the following procedure is output to the runtime (`RAS_Runtime`) and called with `Application.Run "'<workbook name>'!RAS_Runtime.RAS_ShowForm", "<form name>"`.

  ```vb
  Public Sub RAS_ShowForm(ByVal name As String)
      VBA.UserForms.Add(name).Show
  End Sub
  ```

* Excel is brought to the front before the form is shown (if Windows does not allow the foreground switch, the taskbar button flashes).
* A call that shows a modal form does not return until the form is closed. Meanwhile, sync (including the sync on every save) waits.

#### 14.11.9 Creating instances and return values (`new` / `showModal` / `close`)

VBA forms have no way to pass values when creating them (constructor arguments) and no way to receive a value when they are shown modally and closed. So values have to be passed through the default instance and module variables, which makes problems likely: closing with the `×` button unloads the form and the value is lost, or the previous state remains in the default instance. In RAS, you can create a form instance with `new`, pass arguments to `constructor`, show it with `showModal()`, and receive the value of `this.close(value)`.

```typescript
// forms/frmInput.ras
function constructor(name: string, limit: int = 20) {
    this.txtName.text = name;
    this.txtName.maxLength = limit;
}

@on("btnOK.Click")
function ok() {
    this.close(this.txtName.text);       // showModal() returns this value
}

@on("btnCancel.Click")
function cancel() {
    this.close();                        // no value: showModal() returns the type's default ("")
}

// src/main.ras
export function ask() {
    const name = new frmInput("Yamada", 10).showModal();   // name: string
    if (name == "") return;                                // cancelled or closed with the × button
    msgBox(`Hello, ${name}`);
}
```

* **`new FormName(arguments)`:** Creates a new instance of the form. After the module variables are initialized and the `Initialize` handler runs, the code-behind's `function constructor(...)` is called with the arguments. `constructor` is not `export`ed and is written without type parameters or a return type (`E0633`). Default argument values and named arguments work as in ordinary functions. For a form with no `constructor`, write `new FormName()` with no arguments (passing arguments is `E0402`). Each instance has its own module variables (separate from the default instance too).
* **The form type:** The form name is both the default instance and a type name, so you can write `const f: frmInput = new frmInput("x");` and `function edit(f: frmInput)`.
* **`showModal()`:** Shows the form modally, waits until it is closed, and returns the value passed to `this.close(value)`. When it returns, the form has been unloaded (`Terminate` occurs). If the form is closed other than through `close` (the title bar `×`, or `this.close()` with no value), it returns the default value of the return type (`""`, `0`, `false`, `null`, and so on). It can also be used on the default instance (`frmInput.showModal()`).
* **The return type:** Determined from the types of the values of all `this.close(value)` calls in the code-behind (as with function return type inference, differing types give `E0302`; align them with `as`). If no `close` passes a value, it is `void`. Structs cannot be passed (`E0636`). The return value of `showModal()` cannot be used from within the same form's code-behind (`E0634`).
* **`this.close(value?)`:** Can only be written inside the code-behind (`E0635`). A form shown with `showModal()` is hidden and control returns to `showModal()`; any other form (one shown with `show()`) is unloaded (the same as `unload(this)`).
* **`unload(this)`:** Writing `unload(this)` in the code-behind of a form that uses `showModal()` / `this.close()` gives a warning (`W0631`). Referencing a module variable of an unloaded form makes VBA load the form again (`Initialize` occurs), so the return value of `showModal()` cannot be guaranteed. Close with `this.close(value)` / `this.close()`.
* **The `×` button:** A form shown with `showModal()` is hidden, not unloaded, by the `×` button (unless the `QueryClose` handler cancels it), and control returns to `showModal()` (because referencing a member of an unloaded form makes VBA load the form again).
* **Generated VBA:** The following is generated in the code module of a form that uses `showModal()` / `close`. `new` becomes the factory function `New_<form name>` in the generated module `RAS_Glue` (`constructor` is output as `Friend Sub RAS_Construct`).

  ```vb
  ' frmInput
  Private RAS_Result As String
  Private RAS_Modal As Boolean

  Friend Sub RAS_Construct(ByVal name_ As String, Optional ByVal limit As Long = 20&)
      ...
  End Sub

  Friend Function RAS_ShowModal() As String
      RAS_Modal = True
      Me.Show vbModal
      RAS_Modal = False
      RAS_ShowModal = RAS_Result
      Unload Me
  End Function

  Friend Sub RAS_Close(ByVal ras_value As String)
      RAS_Result = ras_value
      If RAS_Modal Then Me.Hide Else Unload Me
  End Sub

  Private Sub UserForm_QueryClose(ByRef Cancel As Integer, ByRef CloseMode As Integer)
      ...(the QueryClose handler)
      If RAS_Modal And Cancel = 0 And CloseMode = vbFormControlMenu Then Cancel = 1: Me.Hide
  End Sub

  ' RAS_Glue
  Public Function New_frmInput(ByVal name_ As String, ByVal limit As Long) As frmInput
      Set New_frmInput = New frmInput
      New_frmInput.RAS_Construct name_, limit
  End Function

  ' Caller
  name_ = RAS_Glue.New_frmInput("Yamada", 10&).RAS_ShowModal()
  ```

* When `ras form pull` converts the code of a form written by RAS, it turns these back into `function constructor` and `this.close(...)`.
* The same works in debug runs (§14.10.7).

#### 14.11.10 Display scaling (DPI)

When the Windows display scaling is other than 100% (125%, 150%, and so on), VBA creates the form's window from the design size, but the sizes of the title bar and border are not scaled in proportion to points. The inside of the form therefore becomes smaller (or larger) than the design, so controls at the right and bottom edges are clipped or extra margin appears. In forms written by RAS, when the form is loaded (`RAS_FormInit`, called at the start of `UserForm_Initialize`; §14.11.5), the inner size (`InsideWidth` / `InsideHeight`) is adjusted to match `form.width` / `form.height`.

```vb
Private Sub RAS_FormInit()
    If Abs(Me.InsideWidth - 240) >= 1 Then Me.Width = Me.Width + 240 - Me.InsideWidth
    If Abs(Me.InsideHeight - 180) >= 1 Then Me.Height = Me.Height + 180 - Me.InsideHeight
    ...(the list items)
End Sub
```

* The display zoom itself (text and controls growing to match the display scaling) is not changed.
* Differences under 1 point (pixel rounding) are not corrected. At 100% display, nothing is done.
* The value is the size rounded to 96 DPI pixels, as when writing (§14.11.1; 340pt becomes 339.75pt).
* If the code-behind's `Initialize` handler changes `this.width` or similar, that takes priority (`RAS_FormInit` runs before the handler).

#### 14.11.11 Limitations

* Custom ActiveX controls cannot be generated (it is an error).
* Editing a form's design or code in the VBE is not reflected in `forms/` automatically. The design can be imported with `ras form pull --force`. Unless it is imported, the next time `forms/` is changed and written, it is replaced with the contents of `forms/` (drift detection is not performed).
* In the code-behind, `@on("<control name>.<event>")` can handle only events of built-in controls. To attach the same handler to multiple controls (an array of controls), use `on` (§12.2.3).
* Importing forms during live sync (`VBComponents.Import`) cannot be tested automatically in an environment without Excel. The structure of the `.frx` is checked against files written by Excel (`crates/ras-form/tests/project.rs`).

#### 14.11.12 Input validation (`validation`)

Form input is validated with rules built zod-style, and errors are shown in a label under each control. As in modern web input forms, a control is validated when its input is committed (focus leaves it), and once committed it is re-validated on each subsequent edit (so the error disappears as soon as it is fixed). The library is the bundled module `validation` written in RAS (`crates/ras-compiler/stdlib/validation.ras`), output only when used.

```typescript
// forms/frmOrder.ras
import * as z from "validation";

const form = new z.FormValidator();       // placed in a module variable, so control events are connected

function constructor() {
    form.rule(this.txtName, z.string().required("Please enter a name").max(20));
    form.rule(this.txtAge, z.int().min(0).max(150));
    form.rule(this.txtMail, z.string().email());
    form.rule(this.chkAgree, z.boolean().required("Agreement is required"));
}

// Change the rules depending on earlier input: rule / remove can be called again at any time
@on("cboKind.Change")
function kindChanged() {
    if (this.cboKind.text == "Corporate") {
        form.rule(this.txtCorp, z.string().required("Please enter the company name"));
    } else {
        form.remove(this.txtCorp);
    }
}

@on("btnOK.Click")
function ok() {
    if (!form.validateAll()) return;      // validates everything, shows errors, and moves focus to the first error
    this.close(this.txtName.text);
}
```

* **Schemas (`ValidationSchema`):** Create one with `z.string()` / `z.int()` / `z.number()` / `z.date()` / `z.boolean()` and chain rule methods (each returns the same schema). A message passed to `int` / `number` / `date` becomes the error for input that does not match the type (`"abc"`).

  | Method | Rule | Default message |
  |---|---|---|
  | `required(msg?)` | Not empty (blank-only counts as empty). For `boolean`, it is checked | Please enter a value / Please check the box |
  | `optional()` | Cancels `required()` | |
  | `min(n, msg?)` / `max(n, msg?)` | For `string`, the number of characters; for `int` / `number`, the value; for `date`, the date (serial value; `cDbl(dateSerial(…))`) is at least / at most `n` | Enter at least `n` characters… / Enter a value of at least `n`… |
  | `length(n, msg?)` | The number of characters is exactly `n` | Enter exactly `n` characters |
  | `positive(msg?)` / `nonnegative(msg?)` | Greater than 0 / 0 or greater | |
  | `regex(pattern, msg?)` | Matches the regular expression (`VBScript.RegExp` syntax) | The format is not valid |
  | `email(msg?)` | Email address format | Enter an email address |
  | `oneOf(values, msg?)` | One of `values` (`string[]`) | Select from the list |
  | `refine(fn, msg)` | `fn(value)` is `true`. It can also refer to the values of other controls (`this.txtA.text`) | |
  | `noTrim()` | Validates without trimming leading and trailing whitespace (by default it is trimmed) | |
  | `check(value)` | Validates a string and returns the error message (`""` if none) (usable outside forms too) | |

  * Values are validated as the control's string. For `TextBox` / `ComboBox` / `ListBox` it is `text`; for `CheckBox` / `OptionButton` / `ToggleButton` it is `"true"` if checked (`""` for `Null`).
  * When the field is empty, no rules other than `required()` are checked (a non-required field may stay empty). Rules are checked in the order written, and the message of the first one that fails is shown.

* **`FormValidator`:**

  | Member | Behavior |
  |---|---|
  | `rule(control, schema, errorLabel?)` | Attaches a rule to a control (replacing any existing one). For a control that has already been committed, the display is refreshed at once with the new rule |
  | `remove(control)` | Removes the rule and clears the error being shown |
  | `has(control)` | Whether it has a rule |
  | `validate(control)` | Validates one control and shows the result; `true` if valid |
  | `validateAll(focus = true)` | Validates all controls that have rules and shows the results; `true` if all are valid. If `focus`, moves focus to the control of the first error (in the order rules were attached). Hidden and disabled (`enabled == false`) controls are not validated, and their errors are cleared |
  | `isValid()` | Returns whether everything is valid, without changing the display |
  | `error(control)` | The error being shown (`""` if none) |
  | `setError(control, msg)` | Shows an error directly (`""` clears it). Use it for the results of checks that rules cannot express |
  | `reset()` | Clears all errors and returns to the uncommitted state (rules are kept) |
  | `errorColor` | Text color of the labels it creates (default `0x0000CC`, red) |
  | `commit(control)` / `edit(control)` / `commitActive(container)` | Called from the event procedures the compiler generates (see below) |

* **The label that shows the error:** If you pass a label you prepared yourself as the third argument of `rule`, `errorLabel`, the error is shown there (`form.rule(this.txtTel, z.string().regex("^[0-9-]+$"), errorLabel: this.lblTelMessage)`; it can be written as a named argument (§3.3)). The label you pass keeps its position, color, and font as they are; only `caption` and `visible` are changed. If you call `rule` again with a different label, the error on the previous label is cleared and shown on the new one. If you call it again with the label omitted, the previous label continues to be used.
  If `errorLabel` is omitted, `<control name>Error` (`txtNameError` for `txtName`) in the same container as the control (form, `Frame`, or `Page`) is used. A label placed in the design keeps its position, color, and font; only `caption` and `visible` are changed. If there is none, it is created the first time an error is shown, with `controls.add("Forms.Label.1", "<control name>Error")`: directly below the control (`top` = the control's bottom edge + 1pt, `left` / `width` the same as the control, height 1.5 times the font + 2pt), with a transparent background (`fmBackStyleTransparent`), the text color `errorColor`, and the same font as the control. Leave room in the design for the label that will be created. When there is no error, the label is hidden.
* **Connection to events:** When the type of a module variable in the form's code-behind is `FormValidator`, the compiler generates the following event procedures for the form's controls (calling them after any `@on` handler). `Exit` of an `MSForms` control cannot be received with `WithEvents` (§12.2.3), so the compiler generates it. While the variable is `null`, nothing happens.

  | Control | Event | What it calls |
  |---|---|---|
  | `TextBox` / `ComboBox` / `ListBox` / `CheckBox` / `OptionButton` / `ToggleButton` | `Exit` (input committed) | `commit`: marks it committed and validates |
  | Same as above | `Change` | `edit`: re-validates a committed control. For `CheckBox` / `OptionButton` / `ToggleButton` / `ListBox`, a change is itself a commit |
  | `Frame` / `MultiPage` | `Exit` | `commitActive`: commits the control inside that had focus (because MSForms does not raise `Exit` for the controls inside when focus leaves the frame) |

  ```vb
  Private form As FormValidator

  Private Sub txtName_Exit(ByVal Cancel As MSForms.ReturnBoolean)
      On Error GoTo RAS_OnError
      If Not form Is Nothing Then form.commit Me.txtName
      Exit Sub
  RAS_OnError:
      RAS_EventError "frmOrder.txtName_Exit", Err.Number, Err.Source, Err.Description
  End Sub
  ```

* **When to attach rules:** Normally in `constructor` (or the `Initialize` handler). When rules change depending on earlier input, call `rule` / `remove` in a handler such as the control's `Change`. If you read other controls' values inside a `refine` function, validation uses their values at that moment on every commit.
* **Generated VBA:** Outputs the standard module `RAS_Validation` (functions that create schemas such as `z.string()`) and the class modules `FormValidator`, `ValidationSchema`, `RAS_ValidationField`, and `RAS_ValidationCheck`. The `refine` function becomes an escaping arrow function (§4.3).
* **Debug runs:** The same works in form debug runs (§14.10.7). The runtime supports `Controls.Add` (`"Forms.<type>.1"`) and `Controls.Remove` for controls added that way, and draws the added controls in the panel.
* Placing a `FormValidator` in a variable of a module in `src/` does not connect events (in that case, call `commit` and so on yourself).
* When the form is closed with the `×` button, `Exit` does not occur (no validation).

#### 14.11.13 Progress bar (`ProgressBar`)

A progress bar combining a label, a percentage, and a bar is placed in the design like a built-in control and operated through properties. MSForms has no progress bar (the Windows common control one is an ActiveX control that is not necessarily present on every PC), so RAS builds one by combining MSForms labels.

```
Upload progress                                    56%
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━──────────────────────
```

```json
{ "id": "pb", "name": "pbUpload", "type": "ProgressBar", "caption": "Upload progress", "value": 56,
  "left": 12, "top": 12, "width": 240, "height": 24 }
```

```typescript
// forms/frmUpload.ras
@on("btnStart.Click")
function start() {
    this.pbUpload.caption = "Uploading";
    for (let i = 0; i < files.length; i++) {
        upload(files[i]);
        this.pbUpload.value = (i + 1) * 100 / files.length;
    }
}

// Can be referenced from other modules too, like a control
frmUpload.pbUpload.value = 0;
```

* **Design properties:** The common properties (`left` / `top` / `width` / `height` / `enabled` / `visible` / `tag` / `controlTipText`; there is no `tabIndex`) and the following. The default size is 200×24 points.

  | Property | Meaning | If omitted |
  |---|---|---|
  | `caption` | The text shown at the upper left | `""` |
  | `value` | The current value (between `min` and `max`) | 0 |
  | `min` / `max` | The range of values (`max` is greater than `min`) | 0 / 100 |
  | `showValue` | Show the percentage (`56%`) at the upper right | `true` |
  | `barHeight` | The thickness of the bar (points) | 4.5 (6 pixels) |
  | `barColor` | The color of the bar | The system color `highlight` (see below) |
  | `trackColor` | The color of the bar's background | `#D7D7D7` (see below) |
  | `foreColor` / `font` | The text color and font of `caption` (`font` is also used for the percentage) | The label default |
  | `valueColor` | The text color of the percentage | `grayText` |

  The validation result code is `UFV024` (`max` is not greater than `min`, `value` is out of range, `barHeight` is outside 0.75 to 1000, an invalid color specification, or one of the label names below is the same as another control).

* **Writing:** `ras pack` / `ras sync` write a progress bar as four labels stacked at the same position.

  | Label | Position | Contents |
  |---|---|---|
  | `<name>_Track` | The bottom edge. Height `barHeight`, the full width | The background (`trackColor`). Its `Tag` holds settings that a label cannot express (`RAS.ProgressBar\|min=0\|max=100\|value=56\|showValue=1`) |
  | `<name>_Bar` | Same as `_Track`. The width is the percentage (rounded to pixels) | The bar (`barColor`). Hidden when the value is at or below `min` |
  | `<name>_Caption` | The top edge. The height is the total minus the bar and a 3pt gap; the width is the total minus the 36pt for the percentage | `caption` (transparent background) |
  | `<name>_Value` | The upper right. Width 36pt | The percentage (right-aligned, transparent background; hidden if `showValue` is `false`) |

  The label names are fixed as `<name>_Track` and so on, so a control with these names cannot be placed on the form (`UFV024`). `ras form pull` turns the four labels whose `_Track` `Tag` starts with `RAS.ProgressBar` back into a progress bar when importing.

* **Operating it from code:** `this.<name>` in the form (`frmUpload.<name>` from other modules) is an object of the bundled class `ProgressBar` (`crates/ras-compiler/stdlib/progressbar.ras`, written in RAS).

  | Member | Meaning |
  |---|---|
  | `value` / `min` / `max` | The value and range (`double`). Values outside the range can be set, and the bar stops at the end |
  | `fraction` / `text` | The progress (0 to 1; read-only) and the string shown at the upper right (`"56%"`; rounded) |
  | `caption` / `showValue` | The upper-left text, and whether the percentage is shown |
  | `barColor` / `trackColor` / `foreColor` / `valueColor` | Colors (VBA color values, such as `rgb(0, 120, 215)`) |
  | `barHeight` | The thickness of the bar (points) |
  | `left` / `top` / `width` / `height` | Position and size (points). Changing them rearranges the labels |
  | `visible` / `enabled` / `tag` / `controlTipText` | Same as a control (`tag` is the `Tag` of `_Caption`) |

  There are no events (`@on("pbUpload.Click")` is an error).

* **Generated VBA:** `Public pbUpload As ProgressBar` is declared in the form's code module and connected to the labels at the start of `UserForm_Initialize` (after `RAS_FormInit` and before the code-behind's handlers). A code module for this is output even for forms with no code-behind. The class module `ProgressBar` and the standard module `RAS_ProgressBar` are output only when a progress bar is placed. It can also be used from hand-written VBA, as in `frmUpload.pbUpload.Value = 56`.

  ```vb
  Public pbUpload As ProgressBar

  Private Sub UserForm_Initialize()
      RAS_FormInit '--- RAS ---
      On Error GoTo RAS_OnError
      Set pbUpload = New ProgressBar
      pbUpload.RAS_Attach Me, "pbUpload"
      …
  ```

* **Default colors:** If `barColor` is omitted, the workbook is written with the system color `highlight` (`vbHighlight`, the background of selected items; `#0078D7` on Windows 10 / 11). The designer draws it as `#0078D7`. The default `trackColor`, `#D7D7D7`, is the gray whose contrast ratio with the form's default background (`buttonFace`, `#F0F0F0`) is the same as that of `#E5E5E5` on white (about 1.26). An `accent=` in the `Tag` of workbooks written earlier is ignored.
* **Debug runs:** The form panel (§14.10.7) draws it as the same four labels as when writing, and operates it with the same class.
* **Designer:** `ProgressBar` is in the "Standard" section of the toolbox. It is drawn on the canvas with the same layout as when written, can be moved and resized like other controls, and the properties in the table above can be edited in the property grid.

#### 14.11.14 File and folder picker (`FilePicker`)

A pair of a text box for entering a path and a button attached to its right. Pressing the button shows `Application.FileDialog` and puts the chosen path in the box. You can also type or paste directly into the box. The dialog's properties have the same names and values as `FileDialog`, and can be written in the design or in code.

```
[C:\Users\me\Documents\report.xlsx            ][...]
```

```json
{ "id": "fp", "name": "fpBook", "type": "FilePicker", "left": 12, "top": 12, "width": 240,
  "title": "Select a workbook", "filters": [{ "description": "Excel workbooks", "extensions": "*.xlsx; *.xlsm" }] }
```

```typescript
// forms/frmImport.ras
@on("fpBook.Change")                       // box event (typing, pasting, or choosing with the button)
function changed() {
    this.btnOK.enabled = this.fpBook.path != "";
}

@on("btnOK.Click")
function ok() {
    this.close(this.fpBook.path);           // the (first) path in the box
}

// Show the dialog from code: an array of the chosen paths. Cancel gives an empty array
export function chooseFolder(): string[] {
    this.fpBook.dialogType = 4;             // msoFileDialogFolderPicker
    return this.fpBook.browse();
}
```

* **Design properties:** The common properties (`left` / `top` / `width` / `height` / `tabIndex` / `enabled` / `visible` / `tag` / `controlTipText`) and the following. The default size is 200×18 points. When the height is too small for the font, it is `UFV022` (warning), as with `TextBox`.

  | Property | Meaning | If omitted |
  |---|---|---|
  | `text` | The path in the box | `""` |
  | `dialogType` | The kind of dialog (`msoFileDialogType`; 1: Open, 2: SaveAs, 3: FilePicker, 4: FolderPicker) | 3 |
  | `title` / `buttonName` | The dialog's title and the text of its confirm button | The dialog default |
  | `allowMultiSelect` | Allows choosing multiple files (`dialogType` 1 and 3) | `false` |
  | `initialFileName` | The location where the dialog opens when the box is empty | `""` |
  | `initialView` | The dialog's view style (`msoFileDialogView`; 0 is the dialog default) | 0 |
  | `filters` | File types: `[{ "description": "Excel workbooks", "extensions": "*.xlsx; *.xlsm" }]` (`dialogType` 1 and 3) | The dialog default |
  | `filterIndex` | The file type selected first (from 1) | 1 |
  | `buttonCaption` / `buttonWidth` | The button's text and width (points) | `...` / 24 |
  | `locked` | Prevents editing the box directly (it can still be chosen with the button) | `false` |
  | `foreColor` / `backColor` / `font` | The box's colors and font (`font` is also used for the button) | The `TextBox` default |

  The validation result code is `UFV025` (`dialogType` is not 1 to 4, the shape of `filters` is wrong or it is written for `dialogType` 2 or 4, `filterIndex` is outside 1 to 1000 or the range of `filters`, `allowMultiSelect` is written for `dialogType` 2 or 4, `buttonWidth` is outside 0.75 to 1000, `initialView` is outside 0 to 9, or one of the part names below is the same as another control).

* **Writing:** `ras pack` / `ras sync` write it as a text box `<name>_Text` (whose width is the total minus the button's width) and a button `<name>_Button` touching its right edge (with `TakeFocusOnClick` set to `False`, so focus stays in the box when it is pressed). The dialog settings are held in the button's `Tag` (`RAS.FilePicker|type=3|multi=0|title=…|filters=Excel workbooks,*.xlsx%3B *.xlsm`; `% | = ; ,` in values are written as `%25` and so on). Controls with the part names cannot be placed on the form (`UFV025`). `ras form pull` turns these two back into a `FilePicker` when importing.

* **Operating it from code:** `this.<name>` in the form (`frmImport.<name>` from other modules) is an object of the bundled class `FilePicker` (`crates/ras-compiler/stdlib/filepicker.ras`).

  | Member | Meaning |
  |---|---|
  | `browse()` | Shows the dialog, puts the chosen paths in the box, and returns them as a `string[]`. On cancel, it leaves the box unchanged and returns an empty array (`length` is 0). If the box has a path, the dialog opens at that location (for FolderPicker, with a trailing `\` added so it opens inside that folder) |
  | `paths` | The array of paths in the box (read-only). Split by `;` and line breaks, with surrounding whitespace and the `"` at both ends (added by Explorer's "Copy as path") removed. An empty box gives an empty array |
  | `path` | The first path in the box (`""` if none). Assigning sets the box to that path |
  | `text` | The string in the box itself. Multiple paths are separated by `; ` |
  | `dialogType` / `title` / `buttonName` / `allowMultiSelect` / `initialFileName` / `initialView` / `filterIndex` | Dialog settings (the properties of the same name on `FileDialog`). They start from the design values |
  | `addFilter(description, extensions)` / `clearFilters()` | Adds a file type / removes all of them |
  | `buttonCaption` / `buttonWidth` / `locked` / `visible` / `enabled` / `left` / `top` / `width` / `height` / `tag` / `controlTipText` / `setFocus()` | Same as a control (`tag` is the box's `Tag`) |

  * When focus leaves the box after a path is pasted (`Exit`), the text is tidied by the same rules as `paths` and rewritten separated by `; ` (`"C:\a b\x.xlsx"` becomes `C:\a b\x.xlsx`).
  * `;` can be used in Windows file names, but in the box it is treated as a separator.
  * From VBA, the return value of `browse()` is `String()`, and on cancel it is an array with no elements (unallocated) (calling `UBound` in hand-written VBA gives error 9). From hand-written VBA, check `fpBook.Path` (on cancel it stays as it was before choosing), or wrap `UBound` after `Browse` in error handling.

* **Events:** `@on("<name>.<event>")` receives events of the box (`TextBox`) (`Change`, `Exit`, `KeyDown`, and so on; the generated event procedure is `fpBook_Text_Change`). The button's `Click` and the box's `Exit` are passed to the class from event procedures the compiler generates, before the form code's handlers (`fpBook_Button_Click` → `fpBook.RAS_Click`). `Change` also occurs when a path is chosen with the button or assigned to `path` and so on.
* **Generated VBA:** As with the progress bar (§14.11.13), `Public fpBook As FilePicker` is declared in the form's code module and connected to the parts in `UserForm_Initialize`. The class module `FilePicker` and the standard module `RAS_FilePicker` are output only when a picker is placed.
* **Debug runs:** The form panel (§14.10.7) draws it as the same box and button as when writing, and operates it with the same class. In runs without Excel, `Show` of `Application.FileDialog` responds the same as `getOpenFilename` (`getSaveAsFilename` for SaveAs) (`ras run --open-file`, `mockGetOpenFilename` in tests; multiple paths as an array, cancel as `false`). With no response, `FileDialog` gives an error saying Excel is required.
* **Designer:** `FilePicker` is in the "Standard" section of the toolbox. It can be moved and resized like other controls. `filters` cannot be edited in the property grid (write it in JSON).

#### 14.11.15 Dialogs built in code (`dialog`)

Dialogs that only let the user pick a button, dialogs with several input fields plus OK / Cancel, and progress bars showing how far a process has come are built from code alone, without creating a form design (`forms/`). The library is the bundled module `dialog` written in RAS (`crates/ras-compiler/stdlib/dialog.ras`).

```typescript
import { Dialog, choose, Progress } from "dialog";
import * as z from "validation";

// A dialog with arbitrary buttons: the number of the button pressed (from 0). × and Esc give -1
export function confirmSave() {
    switch (choose("Save changes?", ["Commit changes", "Commit as new name", "Cancel"], title: "Save", cancel: 2)) {
        case 0: save(); break;
        case 1: saveAs(); break;
        default: return;                                  // cancel or ×
    }
}

// A dialog with input fields (the default buttons are OK and Cancel)
export function exportSheet() {
    const d = new Dialog("Export", "Choose the output settings");
    const kind = d.select("Format", ["CSV", "TSV", "Fixed length"]);
    const file = d.file("Output file", dialogType: 2).addFilter("CSV", "*.csv").required("Please choose an output file");
    const head = d.checkbox("Include headings", true);
    const eol = d.radio("Line ending", ["CRLF", "LF"]);
    const sheets = d.list("Sheets", worksheets.map(s => s.name), multi: true);
    const memo = d.text("Memo", "", multiline: true).rule(z.string().max(200));
    d.onChange((f) => { eol.enabled = kind.index != 2; });   // change items while shown
    if (d.show() != 0) return;                               // 0: OK
    writeFile(file.text, kind.index, head.checked, eol.text, sheets.selected, memo.text);
}

// A modeless progress bar (shown as soon as it is created; the cancel button or × sets cancelled)
export function rebuild() {
    const last = Sheet1.cells(Sheet1.rows.count, 1).end(xlUp).row;
    const p = new Progress("Calculating", max: last);
    for (let r = 1; r <= last; r++) {
        if (p.cancelled) break;
        p.value = r;
        p.message = `Row ${r} / ${last}`;
        work(r);
    }
    p.close();
}
```

* **How it works:** `import`ing the module `dialog` adds to the project an empty form with no controls, `RAS_Dialog` (a bundled design and code-behind), and `ras pack` / `ras sync` write it to the workbook together with the other forms. Each time one is shown, `Dialog` / `Progress` creates an instance with `new RAS_Dialog()`, lays out controls with `controls.add`, and connects events with `on` (§12.2.3). It is unloaded when closed. `RAS_Dialog` does not appear in `forms/`, and `ras form pull` (with no name given) does not extract it either. A form with the same name cannot be placed in the project (if you do, that one is used and the dialogs do not work).
* **`choose(message, buttons, title?, cancel = -1, enter = 0)`:** Places `buttons` right-aligned under `message` and returns the number of the button pressed. `cancel` is the button pressed by Esc (the return value is then -1), and `enter` is the button pressed by Enter (MSForms `Cancel` / `Default`). If the title is omitted, it is `Microsoft Excel`.
* **`new Dialog(title?, message?)`:** Items are laid out in a single column from the top, in the order the item-adding methods are called (the heading goes above the field). `message` is the description above the items.

  | Method | Item | Value |
  |---|---|---|
  | `text(label, value?, multiline = false, rows = 4)` | Text box (Enter inserts a line break if multiline) | `text` |
  | `password(label, value?)` | A text box that hides input with `*` | `text` |
  | `select(label, items, index = 0)` | A drop-down list (no typing) | `index`, `text` |
  | `combo(label, items, value?)` | A combo box that also allows typing | `text`, `index` |
  | `list(label, items, multi = false, rows = 5)` | A list box. With `multi`, a check box per item (scrolls if there are more than the visible rows) | `index`, `text`, `selected` (`string[]`), `isPicked(i)` / `pick(i, on)` |
  | `radio(label, items, index = 0)` | Option buttons | `index`, `text` |
  | `checkbox(caption, checked = false)` | A check box | `checked` |
  | `file(label, path?, dialogType = 3, title?)` / `folder(label, path?, title?)` | A file or folder picker (the `FilePicker` of §14.11.14; `dialogType` is the kind of `Application.FileDialog`) | `text` (the path) |
  | `label(text)` | Text only | `text` |

  * Every method returns an item (`DialogField`). Values can be set before `show()`, and can still be read after `show()` returns (after it closes). Calling `show()` on the same `Dialog` again starts from the values at the previous close.
  * Other members of `DialogField`: `enabled`, `rule(schema)` (a `validation` schema; §14.11.12), `required(message?)` (`z.string().required(message)`; for `checkbox`, it makes checking mandatory), `addFilter(description, extensions)` (`file`), `hint(text)` (a tooltip), `error` (the error being shown), and `control` (the control being displayed; `null` if closed).
  * `buttons(captions, cancel = -1, enter = 0)` replaces the buttons (the default is OK and Cancel, with Cancel on Esc). `width` (the inner width; default 300 points), `title`, and `message` can also be changed before showing.
  * **`show()`:** Shows it modally and returns the number of the button pressed. × and Esc (the `cancel` button) give -1. Any other button validates all items that have rules; if there are errors, they are shown below the field (in the row reserved for items with rules), focus moves to the field of the first error, and the dialog does not close. An item that has been validated once is re-validated on every later change. `ok()` is `show() == 0`.
  * **`onChange((f) => …)`:** Called whenever an item's value changes (`f` is the changed item). Reading and writing item values and `enabled` in the handler is reflected in the controls being shown. **`onSubmit((d) => …)`:** Called after rule validation for any button other than cancel; if it returns `false`, the dialog does not close. **`close(result = -1)`:** Closes from within a handler.
* **`new Progress(caption?, max = 100, title?, cancelable = true, width = 300)`:** Shows modelessly and returns immediately. It lays out a bar (the `ProgressBar` of §14.11.13; colors and so on can be changed through `progressBar`), one line below it (`message`), and, if `cancelable`, a "Cancel" button.
  * `value`, `min`, `max`, `caption`, `message`, `step(by = 1)`, `cancelled` (the cancel button or × was pressed; when pressed, it shows "Cancelling…" and is disabled), and `close()` (may be called any number of times; after closing, `value` still returns the last value).
  * × sets `cancelled` to `true` without closing the form (closing is done by `close()`). When the value is changed and when `cancelled` is read, if at least 0.1 seconds have passed since the last redraw (immediately when `max` is reached), it redraws with `Repaint` and `DoEvents` and accepts button operations.
* **Generated VBA:** The standard module `RAS_Dialogs`; the class modules `Dialog`, `DialogField`, `Progress`, and `RAS_DialogHost`; the parts used (`ProgressBar`, `FilePicker`, `ValidationSchema`, and so on); the `on` classes (`RAS_On_CommandButton_Click` and so on); and the form `RAS_Dialog`. Only the handling of `×` is done by the code of `RAS_Dialog` (`UserForm_QueryClose`).
* **Debug runs:** They are shown in the form panel (§14.10.7) and can be operated. A modeless form draws changes each time `DoEvents` is called while it is shown, and accepts panel operations on the spot (it does not wait). In tests and `ras run` without Excel, showing is error 429, as with other forms.
* **Limitations:** Layout is a single column only, and item sizes are estimated from the number of characters (the form's font, Yu Gothic UI 10pt). Items can be added or removed only before showing. A multi-select list is a series of check boxes, not a list box (because RAS cannot assign to `ListBox.Selected(i)`).

#### 14.11.16 Anchors (`anchor`)

Specifies the edges at which a control keeps its distance when the parent (form, `Frame`, `MultiPage`) is resized, with the same idea as the Windows Forms `Anchor`. MSForms has no such property, so the generated code moves the controls in `UserForm_Resize`.

```json
{ "id": "ok", "name": "btnOK", "type": "CommandButton", "left": 150, "top": 140, "anchor": "bottom,right" },
{ "id": "note", "name": "txtNote", "type": "TextBox", "left": 8, "top": 8, "width": 220, "height": 120, "anchor": "top,bottom,left,right" }
```

* **Values:** A string of `top`, `bottom`, `left`, and `right` separated by commas (or spaces or `|`; case-insensitive; the same edge cannot be written twice), or `none`, which anchors to no edge. If omitted, it is `top,left` (does not move). The designer writes lowercase values in the order `top,bottom,left,right`, and setting `top,left` removes `anchor`. Any other value is an error (`UFV026`). It cannot be written on `Page` (whose size is determined by `MultiPage`) or `ProgressBar` (`UFV005`).
* **How it moves:** When the parent's inner width changes by `dw` and its height by `dh`: horizontally, if both `left` and `right` are set, the width grows by `dw` (never below 0); with only `right`, it moves `dw` to the right; with neither, it moves `dw / 2` (staying centered); with only `left`, it does not move. Vertically, the same applies with `top` and `bottom`. A `Frame` or `MultiPage` whose width (height) grows or shrinks passes the same amount to the controls inside it (for `MultiPage`, the controls of its pages). For `FilePicker` (§14.11.14), when both left and right are set, the text box grows and the button moves right.
* **Generated VBA:** If any control has an anchor, `RAS_FormResize` is generated in the managed area and called from `UserForm_Resize` (if the code-behind has a `UserForm_Resize`, one line `RAS_FormResize '--- RAS ---` is inserted at its start; if not, a `UserForm_Resize` that only calls it is also generated). It changes the `Left`, `Top`, `Width`, and `Height` of controls by the difference in the inner size (`InsideWidth` / `InsideHeight`) from last time. It does not move anything before and after `RAS_FormInit` (§14.11.5) adjusts the form size to the display scaling (§14.11.10) (`RAS_FormResize 1` / `RAS_FormResize 2`). It acts when `Width` / `Height` is changed in code and when the user resizes a form that is `resizable` (§14.11.17).
  ```vb
  Private Sub RAS_FormResize(Optional ByVal mode As Long)
      Static w As Single, h As Single, ready As Boolean
      Dim dw As Single, dh As Single
      If mode = 1 Then ready = False: Exit Sub
      If mode = 2 Then w = Me.InsideWidth: h = Me.InsideHeight: ready = True: Exit Sub
      If Not ready Then Exit Sub
      dw = Me.InsideWidth - w: dh = Me.InsideHeight - h
      If dw = 0 And dh = 0 Then Exit Sub
      w = Me.InsideWidth: h = Me.InsideHeight
      With Me.btnOK
          .Left = .Left + dw
          .Top = .Top + dh
      End With
      With Me.txtNote
          If .Width + dw > 0 Then .Width = .Width + dw Else .Width = 0
          If .Height + dh > 0 Then .Height = .Height + dh Else .Height = 0
      End With
  End Sub
  ```
* `RAS_FormResize` becomes a name that cannot be used in the code-behind. The designer storage has no anchors, so `ras form pull` carries over the `anchor` from the existing `.form.json` to controls of the same name.
* **Debug runs:** When the form's `width` / `height` is changed, controls are moved by the same rules, and then the `UserForm.Resize` handler is called.
* **Designer:** In the property grid's Anchor (Layout), click the bars of the cross-shaped diagram, as in Visual Studio, to choose edges. When the size of the form, a `Frame`, or a `MultiPage` is changed (including the preview while dragging), controls move by the same rules. The form cannot be made smaller than the size at which a control anchored to fixed edges would stick out or a control that stretches and shrinks would fall below 1pt.

#### 14.11.17 Resizing forms (`resizable`, minimum / maximum size)

Lets the user resize the form by dragging its border, and sets the range of the inner size. They correspond to `FormBorderStyle.Sizable`, `MinimumSize`, and `MaximumSize` of Windows Forms. MSForms has none of these, so they are not written to the designer storage; the generated code handles them. Combined with anchors (§14.11.16), controls follow the user's resizing.

```json
"form": {
  "name": "frmNote", "width": 240, "height": 180,
  "resizable": true, "minimumWidth": 200, "minimumHeight": 150, "maximumWidth": 480
}
```

* **Values:** `resizable` is a boolean (default `false`). `minimumWidth`, `minimumHeight`, `maximumWidth`, and `maximumHeight` are in points of the inner size (`InsideWidth` / `InsideHeight`), like `width` / `height`, and 0 or greater (`UFV016`). 0 or omitted means no limit. It is an error when the minimum is greater than the maximum, or when `width` / `height` (240 / 180 if omitted) is outside the range (`UFV027`).
* **Resizing:** For a `resizable` form, `RAS_FormInit` (§14.11.5) calls the runtime's `RAS_FormSizable Me`, which adds a resizing border (`WS_THICKFRAME`) to the window through the Windows API, and then adjusts the inner size (§14.11.10). The runtime (`RAS_Runtime`) includes `RAS_FormSizable` and its `Declare`s (`IUnknown_GetWindow` in `shlwapi`; `GetWindowLongW`, `SetWindowLongW`, and `SetWindowPos` in `user32`) only when the project has a `resizable` form. In environments where the Windows API is unavailable (Excel for Mac), it does nothing.
  ```vb
  Private Sub RAS_FormInit()
      RAS_FormSizable Me
      If Abs(Me.InsideWidth - 240) >= 1 Then Me.Width = Me.Width + 240 - Me.InsideWidth
      If Abs(Me.InsideHeight - 180) >= 1 Then Me.Height = Me.Height + 180 - Me.InsideHeight
  End Sub
  ```
* **Minimum and maximum:** If any is specified, `RAS_FormResize` (§14.11.16) is generated and called from `UserForm_Resize`; it returns an out-of-range size to the nearer end of the range and then moves the anchored controls. It acts both on the user's resizing and when `Width` / `Height` is changed in code (even if the form is not `resizable`). `UserForm_Resize` does nothing while it is restoring the size (`busy`). Windows are in pixels, so differences under 1pt are not restored. While dragging, an out-of-range size may be shown for a moment (because window messages are not intercepted (subclassed)).
  ```vb
  Private Sub RAS_FormResize(Optional ByVal mode As Long)
      Static w As Single, h As Single, ready As Boolean, busy As Boolean
      Dim dw As Single, dh As Single
      If mode = 1 Then ready = False: Exit Sub
      If mode = 2 Then w = Me.InsideWidth: h = Me.InsideHeight: ready = True: Exit Sub
      If Not ready Then Exit Sub
      If busy Then Exit Sub
      busy = True
      If 200 - Me.InsideWidth >= 1 Then Me.Width = Me.Width + 200 - Me.InsideWidth
      If Me.InsideWidth - 480 >= 1 Then Me.Width = Me.Width + 480 - Me.InsideWidth
      If 150 - Me.InsideHeight >= 1 Then Me.Height = Me.Height + 150 - Me.InsideHeight
      busy = False
      dw = Me.InsideWidth - w: dh = Me.InsideHeight - h
      If dw = 0 And dh = 0 Then Exit Sub
      w = Me.InsideWidth: h = Me.InsideHeight
  End Sub
  ```
* `ras form pull` carries over `resizable` and the minimum and maximum from the existing `.form.json`.
* **Debug runs:** A `resizable` form can be resized by dragging the panel's right edge, bottom edge, or bottom-right corner. Including when `width` / `height` is changed in code, the size is brought within the range, then the anchored controls are moved and the `UserForm.Resize` handler is called.
* **Designer:** Resizable, MinimumWidth, MinimumHeight, MaximumWidth, and MaximumHeight in the property grid's Layout. The form's size stays within the range whether changed by dragging or by entering Width / Height, and setting a minimum or maximum that puts the form out of range also changes the form size to it (the same as Visual Studio).

#### 14.11.18 Placeholder (`placeholder`)

While a `TextBox` is empty and does not have focus, a gray hint is shown over the box (equivalent to HTML's `placeholder`). MSForms has none, so when writing, a label overlaid on the box is added, and the generated code switches it between shown and hidden.

```json
{ "id": "name", "name": "txtName", "type": "TextBox", "left": 12, "top": 12, "width": 160, "height": 18, "placeholder": "Enter a name" }
```

* **Values:** A string. An empty string or omission means no placeholder. It can be written only on `TextBox`.
* **Writing:** A label `<name>_Placeholder` is added immediately behind the box (in front in z-order). The label is overlaid inside the box (3pt from the edge), with a transparent background, the text color `grayText`, the same font and `textAlign` as the box, `wordWrap` equal to the box's `multiLine`, `mousePointer` 3 (`fmMousePointerIBeam`), and `Tag` `RAS.Placeholder`. If the box has `text` / `value`, it is written hidden. This name cannot be given to other controls (`UFV028`). `ras form pull` turns a label whose `Tag` is `RAS.Placeholder` back into the `placeholder` of the same-named box with the same parent.
* **Generated VBA:** `RAS_Placeholder` (show / hide) and `RAS_PlaceholderClick` are generated in the managed area and called from the following event procedures. If the code-behind has the same event procedure, a `… '--- RAS ---` line is inserted at its start (if not, one that only makes the call is generated).
  * `MouseUp` of the label: hides the label and calls `SetFocus` on the box (does nothing if the box is disabled).
  * `Enter` of the box: hides it. `Exit`: shows it if the box is empty. `Change`: shows it when the box is empty and has no focus (when `text` is changed in code).
  * `Enter` / `Exit` of a `Frame` / `MultiPage` containing the box: MSForms does not raise `Enter` / `Exit` of the controls inside when focus enters or leaves a `Frame` / `MultiPage`, so the display is decided again then.
  * `UserForm_Activate`: hides the one for the box that has focus at the time of display.
  ```vb
  Private Sub txtName_Enter()
      RAS_Placeholder Me.txtName, Me.txtName_Placeholder, 1
  End Sub

  Private Sub txtName_Placeholder_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
      RAS_PlaceholderClick Me.txtName, Me.txtName_Placeholder
  End Sub
  ```
  The label is aligned with the box's position when shown, and with anchors (§14.11.16) it moves together with the box. When the box's `Visible` is changed in code, it is brought into line the next time the display is decided again (`Change`, focus in and out).
* **Debug runs:** The label is not created; the panel overlays the same hint on the box (an I-beam pointer, and releasing the button focuses the box).
* **Designer:** Placeholder in the property grid's Appearance. For an empty box, the canvas also shows the hint in gray.

### 14.12 Testing (`ras test`)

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

* **Execution order:** Tests in a file run one at a time in the order written (not in parallel). Files may run in parallel (the results do not change because of the isolation in §14.12.6). On the Excel stand-in, the files run in processes of their own, as many at a time as there are CPUs, and the results are shown in the order of the files (each once its file has finished). With `--sequence` (§14.12.7), `--excel`, `--inspect-brk` or `--bail`, one file runs at a time.
* **Hook failures:** If `beforeAll` fails, all tests in that `describe` fail (their bodies are not run). If `beforeEach` fails, the body of that test is not run and the test fails; `afterEach` still runs.
* **Timeout:** The default is 10 seconds per test (`timeout-ms` in `[test]`). When exceeded, the test fails and the run of that file is aborted (the remaining tests fail). Because JavaScript execution cannot be stopped midway, the whole process is terminated.
* **No `async`:** Test bodies run synchronously. `sleep` / `waitUntil` and `DoEvents` behave as in debug runs.

#### 14.12.5 Workbooks and test isolation

* **A new runtime per file:** Each test file runs in a new runtime (module variables, `@init`, application state, Excel stand-in). Module initialization and `@init` run once, before the first use of a module under test in that file (same as §14.10.2). Within the same file, module variables persist across tests (same as vitest).
* **The workbook is restored for each test:** At the start of each test, the state of the workbooks (open workbooks, all cells, formats, names, sheets, selection, calculation mode, the range being copied) is restored to the state at the point when all `beforeAll` hooks enclosing that test have finished. Then `beforeEach` runs. Changes made by a test or its `beforeEach` do not carry over to the next test. Setup done in `beforeAll` (such as writing cells) is included in the state at the start of each test.
* **Default workbook:** The `workbook` in `ras.toml` (§15.2). If there is no `workbook`, a blank workbook with one sheet is used.
* **`useWorkbook(path: string): Excel.Workbook`:** Replaces the project's workbook with the contents of the workbook at `path` (relative to the project root). The workbook's code names (`Sheet1`, etc.) remain those of the project's workbook and are mapped to the sheets of the workbook at `path` (mapped in sheet order; if the workbook at `path` has more sheets, the rest can be referenced by name only). It can be called from `beforeAll` / `beforeEach` / a test body. The original file is not modified.
* **`Workbooks.Open`:** `Workbooks.Open` called from a test loads the file as in debug runs and does not modify the original file (§14.10.8). Workbooks opened this way are also returned to the closed state at the start of each test (those opened in `beforeAll` remain open).
* **File system:** Reads and writes through `Scripting.FileSystemObject` go to the real file system (they are not restored). Files that a test writes should be placed in `tempDir(): string` (an empty folder created for each test and deleted after the test ends). Files that a test reads are found from `projectDir(): string` (the absolute path of the project root).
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
| `toMatchSnapshot(hint?)` | Compares the value with the one recorded before (a snapshot). See "Snapshots" below |

* The type of `expect` is `expect<T>(actual: T)`, and the expected value of `toBe` / `toEqual` must be of a type assignable to `T` (otherwise a type error). When `actual` is `any`, any value is accepted.
* A matcher failure is not caught by `try` / `catch` (§5) (even if you `catch` it inside a test, it is always reported as a failure).
* **Snapshots:** `toMatchSnapshot` compares the value as text (the elements of arrays, `Map`s and structs one a line; strings in `"…"` with line breaks and tabs written `\n` and `\t`) with the one recorded in `__snapshots__/<test file name>.snap` in the folder of the test file.
  * A record is named `<full name of the test>[: <hint>] <n>` (`n`: which call of that name in the test). The file is text, `=== <name> ===` lines each followed by the value, so its diffs can be read. Commit it to the repository.
  * With no record, the value is recorded and the matcher passes (with `--ci` nothing is recorded and it fails). When it differs, it fails showing the first line that differs (recorded, actual). `ras test -u` (`--update-snapshots`) records the differing ones again.
  * Records no test uses any more are reported as unused. `-u` removes them when every test of the file ran (no `-t` filter, `skip`, `only`, or stop by `--bail`). The records of a failed test count as used.
  * In a hook, and `not.toMatchSnapshot`: error 5.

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
* **What the user does:** `simulate(...events: string[])` does what the user does and raises its events (the `@on` handlers run). They are written as for `ras run --event` (§14.13) (`simulate("enter:Sheet1!A2=10")`, `simulate("open", "click:Sheet1!btnRun")`). An error of a handler fails the test. Not available with `--excel` (run-time error 445).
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
| `--excel` | Runs against the real Excel instead of the Excel stand-in (Windows only). See "`--excel`" below |
| `--ci` | Makes `test.only`, dialogs that are not replaced, and snapshots not recorded yet into errors |
| `-u, --update-snapshots` | Records the snapshots again and removes the unused ones |
| `--sequence` | Runs test files one at a time |
| `--bail <n>` | Aborts when the number of failures reaches `n` |
| `--inspect-brk[=[<host>:]<port>]` | Starts the Node that runs each test file with the inspector (`127.0.0.1:0` by default) and stops it at its first line until a debugger attaches. The timeout is turned off. The inspector's address is given by an event `{ "type": "inspector", "file", "url", "pid" }` with `--reporter json`, and on the standard error otherwise. Used by the debugging of tests in the VS Code extension (§14.12.10) |

* **`--excel`:** The JavaScript of the tests runs against the real Excel, through `ras_com.node` (§14.10.3), instead of the Excel stand-in.
  * **Excel and the workbook:** As `ras excel` (§14.17) does, an Excel is started for it alone (shown off the screen, with the VBE's error trapping set to "Break on Unhandled Errors"; §14.17) and the copy of `project.workbook` with the project written into it (`build/test/excel/<book>`; an `.xlsx` becomes an `.xlsm`) is opened. The user's Excel and the original workbook are not used. Excel calls the `@on` handlers as the VBA written into the copy.
  * **Calls of the project's functions:** The functions of the modules of `src/` that a test calls run as the VBA written into the copy, inside Excel, instead of as JavaScript (`[test]` `excel-calls = "vba"`, the default). A call is one `Application.Run` instead of one COM call per cell, as fast as VBA (one report of the 様式2E checker: 154 seconds became 9). It also checks the very VBA that ships.
    * **The bridge:** `ras test` adds the module `RAS_TestBridge` to the copy (not to the project's workbook, nor to `build/`). It holds one procedure for each exported function (not `@on` handlers, generic functions, accessors or extension methods) whose parameters and result are only numbers, strings, `boolean`, dates, enums, `any` / `cellValue` and Excel's objects (`Excel.*`), without `byref` or rest parameters. The procedure initialises the project as a macro does (§12.3) and calls the function with as many arguments as were given (optional ones can be left out). A function that takes or returns arrays, `Map`s, structs or RAS classes runs as JavaScript.
    * **Decided for each test file:** The calls of a test file go to the VBA only when the file (and the test modules it imports) uses the project's modules only by calling functions the bridge can call. A file that creates the project's classes, uses other functions or the variables of a module, or uses replacements (`mock*`), `printed` or `simulate` runs entirely as JavaScript (with part of the project's code in VBA and part in JavaScript, the variables of the modules would be two sets; `printed` cannot receive VBA's `Debug.Print`). With `--inspect-brk` it runs as JavaScript too (for the breakpoints).
    * **Decided for each call:** A call runs as JavaScript when an `any` argument is a RAS object or an array, when an argument in the middle is left out, or while `useWorkbook` has put another workbook in place of the project's.
    * **Errors:** An error in the VBA comes back to the test as a run-time error with the same number and description. It shows the place in the `.ras` file that the error handling of a function the error passed through recorded (`try` and so on; it needs the line numbers of `[build] erl`), and otherwise the place of the test's call (VBA cannot tell a caller on which line of a procedure without error handling the error happened).
  * **A workbook for each test:** When a test starts, every open workbook is closed without saving and the copies taken when the `describe` started (after `beforeAll`) are opened again. They are not reopened when no object of Excel was called since they were last reopened (or copied): a test of a pure function changed nothing (calls of a COM object inside the Node process, such as `VBScript.RegExp`, do not count). `useWorkbook` opens a copy of the file in place of the project's workbook and gives its sheets the code names in order. The workbooks of failed tests (§14.12.8) are saved with `SaveCopyAs` (in the format of the original).
  * **Dialogs:** The dialog watcher of §14.10.6 runs with `dismiss` (nobody is there to answer).
  * **Time:** In a test that runs as JavaScript, each call to Excel is a COM call between processes (0.2 to 2 milliseconds; several times longer with Excel shown than hidden), so a test that reads and writes cells one by one is much slower than on the stand-in or in VBA (about 20 times VBA for the 様式2E checker). A test that calls the project's functions through the bridge is about as fast as VBA. The time-out is 10 times `timeout-ms` (or the test's own). After a test file was ended, Excel is started again.
  * **Paths:** `thisWorkbook.path` is the folder of the copy. Find the files of the tests from `projectDir()`.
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
* The result of a failed test shows, for each workbook saved, the differences of the cells from the start of the test (when the `beforeAll` hooks enclosing it had finished), in the same form as `ras book diff` (§14.14; the first 20 cells in the human-readable output). With `--reporter json` they are `diffs` (`[{ "workbook", "diff" }]`, `diff` as `ras book diff --format json` gives it). A workbook the test opened itself (`useWorkbook` and so on) has no start, so it is not shown. With `--excel`, they are shown against the copy of the workbook as the test started (`.start/`).
* With `save-workbooks = "always"` in `[test]`, the workbooks of passed tests are also saved. With `"never"`, nothing is saved.
* Characters that cannot be used in file names (such as the `>` in `> `) are replaced with `_` (`rebuildReport _ writes twice the row number in column C.xlsx`). Other workbooks opened by the test are saved as `<test full name> - <workbook name>.xlsx`.
* When the workbooks are saved, the workbooks as they were when the test started (after the `beforeAll` hooks enclosing it, §14.12.5) are saved too, under the same names in `.start/` (`build/test/workbooks/<test file name>/.start/<test full name>.xlsx`). The editor compares with them to show the cells the test changed (§14.12.10). A workbook opened during the test has none.

#### 14.12.9 `[test]` in `ras.toml`

```toml
[test]
include = ["test/**/*.test.ras"]   # patterns for test files (relative to the project root)
timeout-ms = 10000                 # timeout per test
excel = "standIn"                  # "standIn" (default) / "com" (same as --excel)
save-workbooks = "failed"          # "failed" (default) / "always" / "never"
event-errors = "fail"              # "fail" (default) / "ignore" (§14.12.5)
excel-calls = "vba"                # with --excel, the project's functions a test calls: "vba" (default; the VBA written into the copy) / "js" (JavaScript; §14.12.7)
```

#### 14.12.10 Editor

* **Test Explorer:** The VS Code extension shows the result of `ras test --list --reporter json` in VS Code's Test Explorer (Testing API) and reflects run results (`--reporter json`). It shows a message (expected and actual values) at the location of the failed matcher.
* **Workbooks of failed tests:** For a test whose result has workbooks (§14.12.8; `workbook` of `--reporter json`), the button (`testing/message/content`) and the context menu (`testing/message/context`) of the failure message, the context menu of the test in the Test Explorer (`testing/item/context`), and the command "RAS: Show the Failed Test's Workbook in Sheet Preview" (`ras.test.openWorkbook`; without an argument, it offers the tests with saved workbooks) show the workbook in the sheet preview (the editor of §14.14). The differences from the workbook as it was when the test started, in `.start/`, are marked (`ras book view --diff`); the project's workbook without one is compared with the project's workbook (`workbook` of `ras.toml`). When the test saved several workbooks, the user chooses which to show. It is shown read-only.
* **Running and debugging:** Tests are run and debugged from the Test Explorer and from the buttons VS Code shows in the gutter next to `test` / `describe` in a test file ("Debug Test" in their context menu); no CodeLens is shown. "Debug" runs that test with breakpoints and stepping, the same as a debug run (§14.10) (including `beforeAll` / `beforeEach`). The VS Code extension runs `ras test --inspect-brk --reporter json` and attaches the debugger at each `inspector` event.
* **Completion and types:** In test files, the test API (§14.12.4–§14.12.6) appears in completion and quick info. It does not appear in modules in `src/`.
* **Test generation:** Above each `export`ed function of a module in `src/` (one that has a body and is not `@on` / `@init`), "Generate Test" is shown (in the VS Code extension, as a CodeLens and the command `RAS: Generate Test` (for the function at the cursor); in the playground, as a line above the function in the editor). Activating it adds a test skeleton for that function to the test file `test/<module key>.test.ras` (`test/util/str.test.ras` for `src/util/str.ras`) and opens the line of the added test. The language server command is `ras.generateTest` (argument `{ uri, name }` or `{ uri, position }`; the result is `{ uri, path, created, edits, line }`), and the playground's wasm function is `generateTest(input, path, name)`.
  * **Skeleton:** One `test` inside `describe("<function name>")`. The arguments (excluding optional ones and rest arguments) become `const`s with type annotations, given placeholder values suited to their types (integer `0`, real number `0.0`, string `""`, `boolean` `false`, date `dateSerial(2000, 1, 1)`, array `[]`, `Map` `new Map<K, V>()`, struct a literal with the non-optional fields, tuple a literal of its elements, enum its first member, function type a lambda returning a placeholder value, `Excel.Worksheet` the code name of the workbook's first sheet (`thisWorkbook.worksheets(1)` if there is no workbook), `Excel.Range` its `range("A1")`, `Excel.Workbook` `thisWorkbook`, other objects `null`), and then the function is called. For an extension method, the `this` argument becomes `target` and it is called as `target.f(...)`. The return value is compared with a placeholder value using a matcher suited to its type (`toBeCloseTo` for real numbers, `toEqual` for arrays, structs, and `Map`s, `not.toBeNothing` for objects, `toBe("")` for `any` / `cellValue`, `toBe` otherwise). For a function with no return value, a comment after the call gives an example of checking a cell value. For a function with arguments, `test.todo("boundary values (…)")` is also added. The skeleton passes the type check and can be run as is (rewrite the placeholder values into the expected values before use).
  * **`import`:** Imports the function and the types (enums, structs, classes) of the `src/` module used in annotations. For types that are not `export`ed, no annotation is written and inference is left to the compiler.
  * **Existing test file:** If the file exists, the names are added to an existing `import { … }` from the same module (if there is none, an `import` is written on the line after the last `import`, and if there is no `import`, at the top). If a top-level `describe("<function name>", () => { … })` exists, the new test is added at the end of its body; otherwise a new `describe` is added at the end of the file. If there is unsaved editor content, it is added to that.

#### 14.12.11 Limitations

* A VBA build (running tests as real VBA) is not provided. Verifying code that has gone through optimizations (bulk transfer, inlining, etc.) is still done on a real machine, as before.
* There is no module mocking (replacing functions of an `import`ed module), and no parallel execution of tests (within a file).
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

* **Running the VBA of a workbook (`--vba <workbook>`; experimental):** Instead of a project, the VBA of the workbook is converted as in §14.10.12 and run (no `ras.toml` is needed; `--project` is not used). The converted project and a copy of the workbook are written to a temporary folder (`--vba-dir <folder>` chooses it) and run there as `ras run` runs a project (`--list`, `--json`, `--arg`, `--event` and the rest work as they are). What the conversion gave (the number of procedures, the procedures that cannot run, the statements that could not be converted) goes to the standard error. The workbook itself is not rewritten. When the result does not compile, the errors are shown and the exit code is 2.
* **Execution:** Outputs JavaScript for debugging to `build/debug/` (same as `ras build --target js`) and runs `ras-main.js` on a JavaScript runtime. Excel operations always go to the Excel stand-in (§14.10.8), even on Windows.
* **Runtime:** Searched for in the order: the environment variable `RAS_NODE`, `node` on the PATH, the VS Code executable (run as Node with `ELECTRON_RUN_AS_NODE`). The Excel stand-in add-on is searched for in the order: the environment variable `RAS_BOOK_ADDON`, `ras_book.node` in the same folder as `ras`. The same applies to `ras test`.
* **What is shown:** The `debug.print` lines (shown during execution), the dialogs that were shown and their responses, run-time errors (VBA error number, description, and `.ras` location), and the diff of changed cells (same format as `diff` in §14.14; it compares the loaded file with the workbook saved in `build/debug/workbooks/`). `--no-diff` suppresses the diff.
* **Dialog responses:** Specify `--msgbox <vbYes etc.>`, `--inputbox <string>`, `--open-file <path>`, and `--save-file <path>` (`false` to cancel) in the order the dialogs appear. An unspecified `msgBox` returns `vbOK` and an unspecified `inputBox` returns the default value (cancel if there is none), and this is shown. A file selection dialog with no response is error 445.
* **Functions with parameters:** `ras run Module.f --arg 3 --arg BranchA` calls a function with parameters (`@udf` functions too) with the values of `--arg` as its arguments, in order. Each value is converted to its parameter's type (`int` / `long` and the like are rounded as VBA's `CInt` / `CLng`, `double` is a number, `boolean` is `true` / `false`, `date` is written as `2026/4/1`, `string` is taken as it is, `any` is a number when it reads as one). A value that cannot be converted raises run-time error 13; a wrong number of arguments, 450. The return value and the values of the `byref` arguments after the call are shown (`result` and `byref` with `--json`). `ras run --list` lists the functions that can be called with arguments, with their signatures, separately.
* **Events (`@on` handlers):** `--event` does what the user does on the stand-in and raises its events (as the run mode of the sheet panel, §14.14): `open` (`Workbook.Open`), `activate:Sheet`, `select:Sheet!A1` (`SelectionChange`), `enter:Sheet!A1=value` (`Change`; nothing after `=` clears the cells), `double-click:Sheet!A1` / `right-click:Sheet!A1` (`BeforeDoubleClick` / `BeforeRightClick`), `click:Sheet!name` (an ActiveX control's `Click` and so on; for a shape or form control, its `@on("<name>.Click")` handlers). The sheet is its tab name or code name. Several are done in order, after the function when one is given; `--event` alone, without a function, also works. An error of a handler goes to `eventErrors` of the result.
* **Replacements:** `--replace-run <macro name>=<module name.function name>` calls a project function instead of the hand-written VBA called with `application.run` (and the hand-written functions declared in `types/*.d.ras`). `--replace-object <ProgID>=<module name.class name>` uses an instance of a project class (or, if a function is specified, its return value) instead of the COM object created with `createObject` / `new`. This is the same mechanism as `mockRun` / `mockCreateObject` in tests (§14.12.6). If the specified function or class does not exist, an error occurs at the time it is called.
* **Specifying in debug runs:** In VS Code debug runs (§14.10), the same things are written in `answers` of `launch.json`: `{ "msgBox": ["vbYes"], "inputBox": ["2026/4"], "openFile": [], "saveFile": [], "run": { "Legacy": "Mocks.legacy" }, "createObject": { "ADODB.Connection": "Mocks.FakeConnection" } }`. Dialogs with no specified response are shown and answered as before. When connected to a real Excel, this also applies to `msgBox` / `inputBox` / `application.run` / `createObject` called from RAS (it does not apply to dialogs shown by hand-written VBA).
* **`--view`:** Creates an HTML file that shows the workbook after the run as a grid in `build/view/<workbook name>.html` (the `view` of §14.14; changed cells are highlighted).
* **`--json`:** Outputs a single object with `entry`, `ok`, `printed` (the `debug.print` lines), `dialogs` (`kind`, `prompt`, `answer`, `answered`), `error` (`code`, `description`, `source`, `file`, `line`), `eventErrors`, `notes`, and `workbooks` (`name`, `file`, `source`, `diff`).
* **Exit code:** 0 if it ends normally, 1 if it ends with a run-time error, 2 if it could not be run, for example because of a compile error.

### 14.14 Viewing and comparing workbook contents as text (`ras book`)

Turns `.xlsx` / `.xlsm` files into text without Excel. It spares AI agents from guessing a sheet's structure or cell contents, and it also gives humans a way to check run results. Reading is done by the same `crates/ras-workbook` as the Excel stand-in.

```sh
ras book dump Book.xlsm                                   # list of sheets, used range, formulas, names, tables
ras book dump Book.xlsm --sheet Sheet1 --range A1:F20     # cell values and formulas
ras book dump Book.xlsm --sheet Sheet1 --format csv       # text (default) / json / csv / markdown
ras book dump Book.xlsm --sheet Sheet1 --styles           # also the formats (font, fill, borders)
ras book diff before.xlsm build/debug/workbooks/Book.xlsm # differences in cells and structure
ras book diff before.xlsm after.xlsm --styles             # also the differences in formats
ras book diff before.xlsm after.xlsm -o diff.csv          # write the differences into a file (csv / md / json / html)
ras book grep apple                                       # find in every sheet (sheet!address <tab> contents)
```

* **`dump` (no sheet specified):** For each sheet, prints its name, code name, visibility, used range, the number of cells with values and formulas, merged cells, filters, tables, data validation, conditional formatting, notes (the cell and the text), hyperlinks (the cell and where it goes), shapes and controls (objects: kind, name, top-left and bottom-right cells, VBA name, text, macro; for charts the kind, series, title and legend; for controls the linked cell, input range and value), the view (frozen panes, split, zoom, page break preview, and hidden gridlines, headings and zeros, when not the default), the outline (the levels of the grouped rows and columns, the summary rows and columns whose detail is hidden, where the summaries are), the page setup (the paper, the orientation, the scale, the margins, the header and footer, the print titles and the rest, where not the default; margins in centimetres), the sheet protection (with a password or not, and what it allows), and the formulas. Hyperlinks to protection, and the workbook's external links (after the names), are for checking before changing them with `ras book edit` (`object`, `link`, `duplicate` and so on; in JSON `hyperlinks`, `objects`, `window`, `outline`, `pageSetup`, `comments` (the threaded comments: cell, author, time, text, replies, resolved), `protection`, `externalLinks`; the protection of the workbook is the workbook's `protection`). With `--sheet` they are in the sheet's information too. Formulas copied down or to the right in the same form (identical in R1C1 notation) are collapsed into one line with the range and the formula of its first cell. The workbook's defined names follow. If the workbook is omitted, the `workbook` from `ras.toml` is used.
* **`dump --sheet`:** Prints one cell with a value per line as `address <tab> value` (for formula cells, `address <tab> formula <tab> → value`). Strings appear as `"..."`, dates as `2026-04-01`, and error values as `#N/A`. `--sheet` takes a sheet name, code name, or 1-based index, and can be given more than once. `--range` is `A1:F20` or `Sheet1!A1:F20`. `--formats` also prints the number format and the cell's display (`Text`).
* **Formats (`dump --sheet --styles`):** After the cell values, prints the cells whose format (font, fill, borders) differs from the workbook's default (the Normal style's font and size, no fill, no borders), cells with the same format together, as `range <tab> format` (e.g. `A1:C1	bold, fill #FFFF00, border-bottom thin`). A range joins the adjacent cells of a row, and those with the rows below that span the same columns (`A1:C2,E2`). Only what differs from the default is printed, in this order: `font "Meiryo"`, `size 14`, `bold`, `italic`, `underline single`, `strike`, `color #FF0000` (the font color; black is not printed), `fill #FFFF00` (a pattern other than solid as `gray125 #FF0000`, a gradient as `gradient`), and `border-left` / `border-right` / `border-top` / `border-bottom` / `border-diagonal-down` / `border-diagonal-up` (the line style such as `thin`, `medium` or `double`, with its color when it is not black). When the four sides have the same border it is written once as `border thin`. Theme colors are printed as RGB. Cells without values are included. The formats of whole rows and columns, alignment, protection, conditional formats and table styles are not. `json` adds `defaultFont` (`name`, `size`) and `styles` (`range` and `style`, where `style` looks like `{"bold": true, "size": 14, "fill": "#FFFF00", "border": {"bottom": "thin"}}`); `markdown` adds a "Formats" section. Not available with `csv`.
* **Large sheets:** By default, up to 200 rows × 50 columns are printed (`--max-rows` / `--max-cols`; `--all` removes the limit), and when output is cut off, the printed range is shown.
* **Formats:** `json` holds the sheet information and `cells` (`address`, `row`, `column`, `type`, `value`, `formula`, and with `--formats`, `numberFormat` and `text`); `csv` / `markdown` tabulate the cells' display.
* **`diff`:** Matches sheets by name and compares values, formulas, and number formats cell by cell. As structural differences, it prints added, deleted, and renamed sheets (renamed = same contents, or swapped one-for-one at the same position) and inserted/deleted rows and columns (inferred from the cell layout: the contents of the rows and columns are aligned by their longest common subsequence, so insertions and deletions at several places are printed too, from the top; not inferred when the part to align is too large). When both rows and columns were inserted or deleted, the lines of one axis are first matched by most of their contents (half of their cells or more, wherever they are on the line), then those of the other axis (of aligning the rows only, the columns only and both, the one that leaves the fewest differences is used). Cells that merely shifted because of an insertion or deletion are not reported as differences. A cell that shifted and changed is shown with its address in the first workbook too (`C6 (← D7)`; `from` in JSON). The cells of deleted rows and columns are listed under that structural difference with their addresses in the first workbook and their contents (`cells` of the structure in JSON). Differences in defined names are printed as well.
* **Formats and files of `diff`:** `--format` is `text` (the default), `json`, `csv` (a change on each line, with the columns `kind,sheet,address,from,before,beforeFormula,after,afterFormula,detail`; `kind` is `cellChanged`, `cellAdded`, `cellRemoved`, `cellDeleted` (a cell of a deleted row or column, with its address in the first workbook in `from`), `rowsInserted`, `rowsDeleted`, `columnsInserted`, `columnsDeleted`, `sheetAdded`, `sheetRemoved`, `sheetRenamed`, `nameAdded` and the like, or the kind of a link, object and so on), `markdown` (the structure as a list and the cells of each sheet as a table) or `html` (the page of `ras book view AFTER --diff BEFORE`). `-o` / `--output` writes into a file (without `--format`, its extension `.csv`, `.json`, `.md`, `.html` or `.txt` gives the format; a CSV gets a BOM for Excel to open it). `--max-cells` (200 by default) limits the cells of text and markdown, and `--all` removes the limits (for html, also the 500 rows × 100 columns shown). Workbooks compared in the sheet preview are exported in the same formats (the grid view of §14.14).
* **`diff --styles`:** Also compares the formats of the cells (as `dump --styles` has them: what differs from the default in font, fill and borders), including cells that have a format and no value. A cell whose format changed is printed as `address <tab> value <tab> format fill #FFFF00 → #00B0F0, bold none → yes` (after `value → value` when the value changed too), a new cell as `format bold, fill #FFFF00`. With `--format json`, the `before` / `after` of a cell get `style` (only when it differs from the default). Without `--styles`, formats are not compared (nor are they in the differences `ras run` shows after a run, or in the comparisons of `ras excel`).
* **Exit code:** For `diff`, 0 if there are no differences, 1 if there are, 2 if reading fails.
* **Links, objects and the others in `diff`:** `ras book diff` also prints hyperlinks (matched by cell), shapes and controls (matched by their number in the drawing, so a renamed shape is compared as the same one), views, outlines, page setups, threaded comments (matched by cell), sheet protection, external links and the protection of the workbook added (`+`), deleted (`-`) and changed (`~`) (in JSON `others`). The differences of `ras run` and `ras test` are of cells, structure and names only.
* **`grep`:** Finds in the cells of every visible sheet (the hidden sheets too with `--hidden`; give sheets with `--sheet`) as the sheet preview's Find (Ctrl+F) does, and prints the cells found as `sheet!address <tab> contents`, one per line, in the order of the sheets and by rows (a sheet whose name has spaces and the like as `'Sales 2026'!B2`; line breaks in a cell as `\n`). As in Excel, `*` in the text is any characters, `?` one character, and `~` the next character as it is (`~*`). `--look-in` is `formulas` (the default: the formulas, and the typed values of cells without one), `values` (what the cells show) or `notes` (the notes). `--match-case` matches case, and `--whole` finds only cells whose whole contents match. The count goes to standard error. `--format json` prints `{ "file", "found": [{ "sheet", "codeName", "address", "row", "column", "text" }] }`. The exit code is 0 when something is found, 1 when nothing is, and 2 when the workbook cannot be read.
* **Out of scope (`dump` / `diff`):** Formats other than font, fill and borders (alignment, protection, and so on), column widths and row heights, the formats of shapes (fill, line and so on) and the contents of charts, and differences in VBA code (extract with `ras unpack` and compare).

**Grid view (`ras book view`):** The Excel stand-in keeps formatting but does not render it, so there is a separate view for people to look at sheets.

```sh
ras book view Book.xlsx                                        # creates build/view/Book.html (--open opens it in the browser)
ras book view build/debug/workbooks/Book.xlsx --diff Book.xlsx # highlights changed cells
ras run Report.rebuildReport --view                            # shows the workbook after the run, with changes highlighted
```

* **Output:** A single self-contained HTML file that references no other files (`-o` for the output path, `--stdout` for standard output). It shows a grid with row numbers and column headings, the sheet tabs, and the address and formula (or value) of the selected cell. As in Excel, the grid draws gridlines even over ranges with no data and continues to the edge of the screen, with rows and columns growing as you scroll (it follows hidden rows and columns and the sheet's "hide gridlines" setting).
* **Formulas:** Selecting a formula cell shows the formula in the formula bar, color-codes the cell references in it, and surrounds each referenced cell with a frame of the same color (as when editing a formula in Excel). Hovering over a formula cell shows the formula in a tooltip. The bar's "Show Formulas" (Ctrl+` / Ctrl+Shift+@) works like Excel's "Show Formulas": cells show the formula instead of the value (cells with plain values show the value as entered) and column widths double.
* **Name box and Go To:** The name box shows the address of the active cell (or the name, if the selection equals the range of a defined name). Typing a cell address, a range (`B2:D5`, `3:5`, `B:D`, `Sheet2!A1`), or a defined name into the name box and pressing Enter selects it (switching to another sheet if needed; names are looked up in the current sheet first). Ctrl+G (also F5 in an editable grid; in a browser F5 remains reload) opens "Go To" (a list of names and an input for the reference).
* **Find (Ctrl+F):** You specify the text to find, where to search (sheet or workbook), what to search (formulas, values, notes), match case, and match entire cell contents. "Find Next" (Enter; Shift+Enter for previous) moves to the next matching cell after the active cell (in row order), and "Find All" shows a list of matching cells (click to jump). `*`, `?`, and `~` are wildcards as in Excel. The search covers the cells that are drawn (see "Large sheets").
* **Status bar:** When two or more cells are selected, it shows the number of non-empty cells (count) and the average and sum of the numeric (including date) cells (cells in hidden rows and columns are not counted). As in Excel 2021, the average and sum are shown in the number format of the active cell (for General, the General display up to 11 characters, without thousands separators; for a time-only format, `[h]:mm:ss`), and if any cell holds an error value, only the count is shown. Number formats the page cannot apply (fractions, conditions, Japanese era names, etc.) are shown as General. On the left it shows "Ready", "Enter", "Edit", and "Point" (while a reference is being entered into a formula).
* **Notes, data validation, freeze panes:** Cells with notes (comments) get a red triangle in the upper-right corner, and hovering shows the note (author and body). Selecting a cell with list data validation shows a button to the right of the cell (not shown if "In-cell dropdown" is turned off in the file), and shows the input message below the cell if there is one. List values are read from `"a,b,c"`, a cell range (including on other sheets), or a name (empty cells are skipped; up to 1000 items). Frozen panes keep the frozen rows and columns on screen while scrolling (shapes, selections, and reference frames over them stay too) and draw a line at the boundary. For a file whose frozen pane's top-left is scrolled (`topLeftCell` is not A1), the rows above and columns to the left of it are also drawn frozen.
* **What is drawn:** Cell display (with the number format applied); fonts (name, size, bold, italic, underline, strikethrough, color; for strings with per-character formatting (rich text), characters are drawn with their own fonts (including superscript and subscript), and rows without a specified height fit the largest character, as in Excel); fills; borders; horizontal and vertical alignment (numbers and dates with no specification to the right, booleans and error values centered); wrapping; indents; column widths and row heights; hidden rows and columns (collapsed, with the boundary indicated); merged cells; filter headings; sheet tab colors; hidden sheets. A string whose right-hand neighbor is empty overflows into it, as in Excel (no gridlines are drawn over the overflowed range or filled cells). Row numbers and column headings are the same size as in Excel 2021 (11pt Yu Gothic, column heading height 24 px, scaled with zoom). Cells whose formula results in an error value get the same green triangle at the upper left as Excel's error checking. When a sheet is opened, the selection saved in the file (that of the active pane) is selected.
* **`--diff <before>`:** Marks cells that differ from `before` (the same comparison as `diff`), and shows a list of changes (click to jump to the cell) and the previous contents. The headers of inserted rows and columns are green, and where rows or columns were deleted a red line is drawn above the row header (left of the column header; hovering shows the deleted cells with their addresses in the first workbook and their contents). The list shows, by sheet, the rows and columns inserted and deleted (the deleted cells can be opened), and for a cell that shifted and changed, its address in the first workbook (`← D7`). A switch above the list changes between the grid and the rows of the differences. The rows are shown as GitHub shows a diff: for each sheet, the rows that changed with two rows around them, in a table with their row numbers in both workbooks (headed “Old” and “New”), − (red: rows deleted, and changed rows as they were) and + (green: rows inserted, and changed rows as they are) (the changed cells darker, inserted columns green, deleted columns red and struck through, where there is no cell hatched; the row numbers and the column letters are gray headers as the grid's, those inserted and deleted with green and red text). The rows not shown are folded as “⋯ Rows 9–28 (20 rows)”, opened with a click. A click on a row number goes to that row in the grid. The heading of each sheet has the numbers of rows added and deleted, and the rows and columns inserted and deleted. The page opens as it was last switched to, else at the rows when workbooks are compared (`ras book diff --format html`, `ras book view --diff-rows`, VS Code's “RAS: Compare Workbooks”, RAS on web's “Compare with Another Workbook…”) and at the grid otherwise. When something holds the page (VS Code's sheet preview, the playground, RAS on web), the list's [Export…] writes the differences into a CSV, Markdown, text, JSON or HTML file (the same as `ras book diff -o`).
* **Large sheets:** By default, up to 500 rows × 100 columns per sheet (`--all` removes the limit).
* **`--sheet <sheet>`:** Specifies the sheet to show first by code name or sheet name (if both match, the sheet with that code name; an error if none). If not specified, the sheet is chosen in this order: the sheet shown last time, the first sheet with changes, the active sheet.
* **Shapes, pictures, controls:** Items in the sheet's drawing (including those with a macro assigned that runs on click) are drawn over the cells. Shapes (all preset shapes and freeforms, fills, lines, arrowheads, shadows, glow, reflection, text and vertical text), text boxes, WordArt (text transforms, gradients, outlines, shadows), connectors, groups, SmartArt (from the drawing Excel saves (`xl/diagrams/drawingN.xml`); Excel saves the size of a sheet's SmartArt frame as 0 × 0, so the size is determined from the anchor), pictures (PNG, JPEG, GIF, SVG, etc.; EMF is drawn by converting GDI records (lines, shapes, paths, text, bitmaps, transforms, clipping) to SVG; EMF-only-EMF+ files and WMF get an "image in an unsupported format" frame), and embedded objects (the picture is drawn over the object's shape fill and under its line; a new Excel object has a white fill and a black 0.75pt line; when there is no picture or it cannot be drawn, the file's icon is drawn with its name below (the embedded file's name, or the program's name if it is not a file), laid out like Excel's icon picture; which icon appears depends on the PC's file associations and cannot be known in a browser). Form controls (button, check box, option button, list box, combo box, spin button, scroll bar, label, group box, text box) and ActiveX controls (MSForms CommandButton, CheckBox, TextBox, etc.; caption, value, colors, and font are read from the saved control data) are drawn in the Windows look, and those with a linked cell show that cell's value (checked state, selected item). ActiveX controls other than MSForms are drawn with their saved picture. Charts are drawn as SVG: column and bar (clustered, stacked, 100%), line, area, pie and doughnut, scatter and bubble, radar, and combinations of them (secondary axis). Title, legend, axes (ticks, axis labels, number format, minimum and maximum, reversed), gridlines, data labels, series and element colors (color styles, theme colors). Series values are read from the current values of the referenced cells (values changed by a run also appear in the chart; if they cannot be read, the chart's cache is used). 3-D charts are drawn as 2-D, and newer types (waterfall, treemap, etc.) and contour charts become a frame with the title. Clicking shows the name in the name box and the assigned macro in the formula bar. The shape drawing follows the xljs print implementation (`src/api/xlsx_shape.rs`). How shape geometry (preset shape and WordArt definitions and their evaluation), colors, anchors, and part relationships are read is shared with xljs and lives in spreadsheet-core's `drawingml` (it reads the drawing XML tree, `tree::Tree`, that the spreadsheet-core model writes). Sheet view settings (gridlines, zoom, panes, selection), table styles (including custom ones) and filter buttons, and the font and alignment of the Normal style are read from the spreadsheet-core model.
* **`--drawings <workbook>`:** Reads shapes, pictures, and controls from this workbook. A workbook saved by the Excel stand-in (the result of `ras run`, a snapshot during debugging) keeps cells, formatting, shapes, and controls, but drops things spreadsheet-core does not hold, such as the VML of form controls; so `ras run --view` and the editor specify the pre-run workbook (the stand-in does not modify shapes).
* **Conditional formatting and tables:** Conditional formatting draws the formats of rules (fill, font color, bold, italic, underline, strikethrough, borders, number format) for cell value, formula, top/bottom, above/below average, duplicate/unique, text, blanks, errors, and dates (today, this week, last month, etc.), plus color scales, data bars, and icon sets, following priority and "Stop If True" (matched to the xljs print implementation; today's date is the same as the Excel stand-in's TODAY). Tables draw the fill, bold, font color, and borders of the table style (the workbook's own style, or the built-in light, medium, and dark styles approximated per family) beneath the cell's own formatting (header row, total row, banded rows, first and last columns). Table headings get filter buttons (except for columns whose button is hidden; a filtered column shows ▼) (display only; what can be filtered in the grid is the sheet's filter). Icon set arrows and quarter circles use the shapes and colors of Excel 2021, are drawn 16 px in size at the left of the cell (vertically centered if the cell is vertically centered).
* **Hyperlinks and zoom:** Cells with hyperlinks (cell links, and the `HYPERLINK` function with the address written as a string) navigate to the target on click (locations and names in the workbook are selected; http, https, and mailto open in the browser (VS Code in the editor); in RAS on web, links to other workbooks open in another tab (§14.10.11); other links are not opened). Holding the mouse down selects the cell. Zoom at the right of the status bar (10–400%, Ctrl+wheel) scales the view. Initially the file's sheet zoom (`zoomScale`) is used, and a changed zoom is remembered per sheet by the panel (it is not written to the file).
* **What is not drawn:** Chart details (trendlines, error bars, data tables, axes and gridlines with changed formatting, shape effects), note formatting and the always-show setting (notes appear only on hover), threaded comments (shown as the legacy notes Excel saves alongside), diagonal borders, and Japanese-era built-in number formats (27–29, 36, 50, 51, 54, 57, 58). The conversion from formatting to CSS (theme colors, border styles, pixel width of columns) follows the xljs print (PDF output) implementation.
* **Editor:** The VS Code extension shows the same page in a panel (sheet preview). "RAS: Show Workbook in Sheet Preview" (also shown in the right-click menu of `.xlsx` / `.xlsm` in the Explorer) shows the workbook file, and a result workbook under `build/` is shown with the differences from the project's workbook highlighted. In Excel-less debug runs (§14.10.8), each time execution stops at a breakpoint or step, it shows the workbook at that moment and highlights cells that changed since the last stop (the first time, cells changed from the file) (not shown if the setting `ras.debug.sheetView` is `off`). "RAS: Show Sheet Preview" shows the project's workbook with that sheet, for a sheet file (`objects/<code name>.ras`; §12.2; `ThisWorkbook.ras` is excluded) (`ras book view --stdout --sheet <code name>`). It appears in the editor title bar and right-click menu and in the Explorer right-click menu (which files qualify is tracked by the extension, which watches `.ras` changes and keeps the context key `ras.sheetFiles`). At every stop, the extension evaluates `$rasBookSnapshot(<folder>)` in the debuggee to have it write out the open workbook, and shows the output of `ras book view --stdout` (shapes are loaded with `--drawings` from the source workbook). When the project's workbook is shown, as in the form designer (§14.11), you can open or add the handler for an event from the right-click menu of a shape or control, the ribbon's Shape Format tab "View Code", the events in the right pane, or double-click (default event). For ActiveX controls (§12.2.1) this is a function with `@on("<control name>.<event>")` in the sheet file (choose the event from a list); for shapes, pictures, charts, and form controls, a function with `@on("<shape name>.Click")` in the sheet file (§12.2.1; if there is none, a `function <name>Click()` is added). The generated macro (`Sheet1.button1_click`) is registered in the workbook with the `macro` op of `ras book edit`. If another macro is already registered, it is opened (the "Assign function to click event…" and "Assign click event…" items in the right-click menu let you choose either an `@on` handler or a function in the files under `objects/` and `src/`; for list and combo boxes it is called the "selection event", for spin buttons and scroll bars the "change event". The assigned function is opened with "View Code"). The page's JSON gives objects `activex` (the MSForms kind; empty for other ActiveX controls), `onAction` (a macro can be assigned), and `shapeId` (the control's shape number).

**Cell editing (`ras book edit`, the editor's sheet preview):** Rewrites the workbook file so that the result is the same as editing the cells in Excel. It is a way to fix workbook data in environments without Excel, and the editor's sheet preview (above) can edit cells with the same processing.

```sh
ras book edit Book.xlsm --sheet Sheet1 --set B2=100 --set "C2==B2*2"   # enter into cells
ras book edit Book.xlsm --sheet Sheet1 --clear A1:C3                    # clear formulas and values
ras book edit Book.xlsm --sheet Sheet1 --insert 3:4                     # insert rows (B:C for columns, B2:C3 for cells)
ras book edit Book.xlsm --sheet Sheet1 --delete B2:C3 --shift left      # delete cells and shift left
ras book edit Book.xlsm --op '{"op":"copy","sheet":"Sheet1","from":"A1:B2","to":"D1"}'
```

* **Edits:** Specified with `--op` (JSON of one edit or an array of them; may be given more than once) and `--ops-file <file>` (`-` for standard input). `--set` / `--clear` / `--insert` / `--delete` are the shorthand forms in the table below and are performed in this order, followed by the JSON edits. An edit names its sheet with `sheet` (sheet name, code name, or 1-based index); if absent, `--sheet`; if that is absent too, the first sheet. If the workbook is omitted, the `workbook` from `ras.toml` is used.

  | `op` | Arguments | Description |
  |---|---|---|
  | `set` | `range`, `text` | Enter into cells. `text` is read the same way Excel reads input (a leading `=` makes it a formula; numbers, dates, times, percentages, and booleans become those values; dates and the like also get a number format). With a range, the same content goes into all cells, and relative references in formulas are shifted from the first cell (Ctrl+Enter). Adding `runs` (`[{"t": "red ", "f": {...}}, {"t": "text"}]`) sets formatting for parts of the string (rich text; same as selecting some characters while editing a cell in Excel and formatting them). `f` is the font for that part, with `name`, `size` (pt), `b`, `i`, `s` (strikethrough) (booleans), `u` (`single` / `double` / `singleAccounting` / `doubleAccounting`), `color` (`"#RRGGBB"`), and `va` (`superscript` / `subscript`). Parts without `f` use the cell's font. The `t` values concatenated must equal `text` (excluding a leading `'`), and it is applied only when the entered result is a string cell (formulas, numbers, etc. are entered normally). A `set` without `runs` makes the cell an unformatted string. Shorthand: `--set B2=100` |
  | `values` | `at`, `rows` (array of arrays of strings) | Enters each row's strings, with `at` as the top-left (pasting from outside) |
  | `clear` | `range` | Clears formulas and values (keeps formatting). Shorthand: `--clear` |
  | `insert` | `range`, `shift` (`down` / `right`) | `3:5` inserts rows, `B:D` columns, `B2:C3` cells, and moves the cells that were there down (`right` for right). Shorthand: `--insert` (direction with `--shift`) |
  | `delete` | `range`, `shift` (`up` / `left`) | Deletes rows, columns, or cells and closes the gap with the cells below (`left` for the right). Shorthand: `--delete` |
  | `copy` | `from`, `fromSheet`, `to` | Copy and paste (shifts relative references in formulas; pastes formatting and merged cells too). If `to` is an integer multiple of the size of `from`, it is pasted repeatedly |
  | `move` | `from`, `fromSheet`, `to` | Cut and paste (references to the moved cells and defined names follow) |
  | `fill` | `range`, `dir` (`down` / `right`) | Copies the first row (column) of the range to the rest (Ctrl+D / Ctrl+R) |
  | `autofill` | `from`, `to` | Fill handle. `to` is `from` extended in one direction (up, down, left, or right). Two or more numbers or dates form an arithmetic series (least-squares line), a single date advances by one day, a string containing a number (`Round 1`, `No.008`) increments the number, formulas are copied with relative references shifted, and anything else is repeated. Formatting is copied too |
  | `format` | `range`, `set` | Sets formatting. Keys of `set`: `bold` / `italic` / `underline` / `strike` / `wrap` (booleans), `fontName`, `fontSize` (pt), `color` / `fill` (`"#RRGGBB"`; `null` is automatic / no fill), `align` (`left` / `center` / `right` / `general`), `valign` (`top` / `middle` / `bottom`), `numberFormat` (number format code), `border` (`all` / `outline` / `thick` / `top` / `bottom` / `left` / `right` / `diagonalDown` (＼) / `diagonalUp` (／) / `none` (also removes diagonal borders)), `style` (cell style: `Hyperlink` is Excel's Hyperlink (one of the 8 built-in styles; if the file lacks the style, it is added, as Excel does, as the Normal font with underline and the theme's link color), `Normal` resets to Normal). A cell with no formatting changes starting from the Normal style's formatting (font, alignment), as in Excel. It can also be applied to whole rows and columns (`3:5`, `B:D`) |
  | `clearFormats` | `range` | Clears formatting (also unmerges) |
  | `size` | `range` (`B:D` or `3:5`), `px` | Column width / row height. Specified in pixels as the grid draws at 100% (for columns 8 px is one character; for rows 1 px is 0.75 pt). As in Excel, 0 hides, and specifying a size for a hidden row or column shows it again |
  | `fit` | `rows` (`[[row (from 0), px], ...]`) | Sets rows without a specified height to a height fitted to the font (as in Excel, only `ht` is written and `customHeight` is not added). Rows with a specified height and hidden rows are unchanged. The sheet preview sends this together with `format` ops that change the font name or size, and with `clearFormats`, attaching heights measured in the browser (the font's ascent plus descent in integer pixels, plus 2 px) |
  | `fit` | `range` (`A:C` / `3:5`; for a range of cells, `columns`) | AutoFit of row heights or column widths (Excel's `AutoFit`). Without `rows`, the widths of the text and the heights of the lines are estimated from the font's name and size. A column fits its widest text; a column without text is unchanged. A row fits the tallest font of its cells (times the lines of wrapped text), and is no lower than the row's format (or the workbook's default font). A row given a height loses it (as in Excel). Merged cells and hidden rows and columns are left out |
  | `hide` | `range` (`B:D` or `3:5`), `hidden` | Hide and show rows and columns |
  | `merge` / `unmerge` | `range`, `across` | Merge cells (`across` merges per row) and unmerge. As in Excel, merging keeps only the contents of the top-left cell |
  | `pasteSpecial` | `from`, `fromSheet`, `to`, `paste` (`all` / `formulas` / `values` / `formats` / `allExceptBorders` / `columnWidths` / `formulasAndNumberFormats` / `valuesAndNumberFormats`), `operation` (`none` / `add` / `subtract` / `multiply` / `divide`), `skipBlanks`, `transpose` | Paste Special (same as the Excel stand-in's `PasteSpecial`). If `to` is an integer multiple of the size of `from`, it is repeated (with `transpose`, once from the top-left cell). Formulas are pasted as in Excel: with `transpose`, references pointing inside `from` go to the swapped positions (the `$` of row and column are swapped too), other references without `$` swap the row and column of their offset from the cell, and references with `$` stay as they are. Pasting formulas with `operation` makes formulas combined with the destination (`=100+(B1*2)`, `=(C1*3)+(B1*2)`) |
  | `sort` | `range`, `by` (column letter) and `desc`, or `keys` (`[{ "by": "B", "desc": true }, ...]`; up to 64, earlier ones take priority), `header`. A key with `fillColor` (`#RRGGBB` / `none`), `fontColor` (`#RRGGBB` / `auto`) or `icon` (`{ "set": "3Arrows", "index": 1 }` / `none`) sorts by a color or an icon instead of the values | Sorts rows. If `range` is a single cell, sorts the filter range containing that cell, or if none, the current region. If `header` is omitted, it is inferred whether the first row is a header. A key by a color or an icon moves the rows whose cell shows it (counting the colors and icons conditional formats give) to the top (the bottom with `desc`); the other rows keep their order (as in Excel) |
  | `filter` | `range`, or `off: true` | Sets (a single cell means the current region) and removes an AutoFilter |
  | `filterBy` | `column` (column letter), and `values` and `blanks`, `criteria` (`[[operator, value], [operator, value]]`; operators are `=` `<>` `>` `>=` `<` `<=`, and values may use `*` `?`) and `and` (default `true`), `top` or `bottom` (count) and `percent`, or `clear: true`. With `table` (a table's name), the filter of that table | Filters a filter column (keeps rows whose display is any of `values`, rows with empty cells if `blanks`, rows satisfying one or two comparisons, or the top/bottom rows) and clears it. It is written to the file as `filters` / `customFilters` / `top10` (a table's into the table's `autoFilter`; filtering a table by a color or an icon is not supported yet) |
  | `macro` | `object` (object name) or `shape` (the VML shape number of a form control; 1025 for `_x0000_s1025`), `macro` (`Sheet1.button1Click`) | Assigns a macro (`OnAction`) to a shape, picture, chart, or form control. Writes the drawing's `macro` attribute and, for form controls, `[0]!<macro>` into the sheet's `controlPr` `macro` and the VML `x:FmlaMacro`. Cells are not changed |
  | `freeze` | `at` (one cell), or `off: true` | Freezes and unfreezes panes. Freezes the rows above and the columns to the left of `at` (`A2` is the top row, `B1` the first column, `A1` does not freeze). Rewrites the `pane` and `selection` of the sheet's first `sheetView` in the same form as Excel, and sets `topLeftCell` to A1. Cells are not changed |
  | `split` | `at` (one cell), or `off: true` | Splits the window (not frozen; Excel's View → Split) and takes the split away. Splits above and to the left of `at`, counted from the top left cell shown. `xSplit` / `ySplit` of the `pane` (twentieths of a point from the top left with the headings) are worked out as the stand-in's `Window.Split` does and written in Excel's form (no `activePane` or `state`). Frozen panes go. Cells are not changed |
  | `externalLink` | `action` (`break` / `change` / `update`), `link` (the workbook linked to: its path as `dump` lists it, or its file name), and for `change` `to` (the workbook to link to, from the workbook's folder) | Breaks, changes or updates a link to another workbook (Excel's Data → Edit Links), as the stand-in's `Workbook.BreakLink` / `ChangeLink` / `UpdateLink` do (see "External links"). Rewrites the cells and names whose formulas change, the link's part and the list of links (`externalReferences`). Relative paths are from the workbook's folder (`ras book edit` gives the folder of the file it edits) |
  | `table` | `range`, `header` (default `true`), `name` | Creates a table (Ctrl+T). If `range` is a single cell, the filter range containing that cell, or if none, the current region. Whole rows and columns are narrowed to the used range. If `header` is `false`, cells are inserted above the range (shifting down) and the headings "Column1", "Column2", … are entered. As in Excel 2021, headings that are empty become "Column<n>", and those equal to an earlier one (case-insensitive) get <n> appended (<n> is a single counter shared by both: from 1 (2 or more when appended), the next after each name made; numbers that collide with other headings in the row are skipped; `[q, , q, ]` becomes `[q, Column1, q2, Column3]`), and non-string headings (numbers, formulas) become strings as displayed. If the name is omitted, it is "Table<n>" (not colliding with other tables or defined names). Adds the table part (`xl/tables/table<n>.xml`, style `TableStyleMedium2`) and the sheet's `tableParts`, relationship, and content type. If the sheet's filter overlaps the range, it is removed. Ranges overlapping other tables or merged cells are refused |
  | `tableResize` | `table` (the table's name), `range` | Resizes a table (`ListObject.Resize`). The row of headings and the first cell cannot change. Columns added are named by their heading cells (an empty one gets "Column<n>", written into it); columns taken away go. The table's range and its filter's change. With rows added, the columns whose rows all have the same formula (calculated columns) continue it into the new rows (as in Excel) |
  | `pivot` | `range` (the top-left cell), `source` (`Sheet1!A1:C9`, `A1:C9` on the same sheet, one cell for the current region around it, or the name of a table or a defined name), `name` (default "PivotTable<n>"), and the keys of `pivotEdit` | Creates a PivotTable (Insert > PivotTable). Makes a pivot cache of the source, sums it up on spreadsheet-core's model of PivotTables, and writes the cells laid out, headed (行ラベル, 列ラベル, 総計) and sorted (kanji by their codes, kana in the syllabary's order) as Excel (Japanese) does. Written to the file as `pivotCacheDefinition` / `pivotCacheRecords` / `pivotTable`. It cannot be put over another PivotTable or a table |
  | `pivotEdit` | `table` (the PivotTable's name), and `rows` / `columns` / `filters` (arrays of field names; `Σ 値` places the values when there are several), `values` (an array of field names or `{field, function, name, format}`; `function` is `sum`, `count`, `average`, `max`, `min`, `product`, `countNums`, `stdDev`, `stdDevp`, `var` or `varp`), `show` (`{field: [items shown] or null (all)}`), `filter` (`{field: item or null (all)}`), `subtotals` (`{field: true or false}`), `sort` (`{field: "ascending", "descending" or "manual"}`), `grandTotals` (`true` / `false` or `{rows, columns}`), `layout` (`compact`, `outline`, `tabular`), `style` (`PivotStyleLight16` and the like; `""` for none), `rename` | Changes in the field list, and the settings of PivotTable Analyze and Design. Only the keys given change, and the cells are laid out again. Fields no longer in the arrays of `rows` and the others are taken off. Filters go above the PivotTable, which moves down only when there is no room above it (as in Excel) |
  | `pivotRefresh` | `table` (every one of the sheet when omitted) | Refresh (Alt+F5). Reads the source again into the cache, and lays out again the PivotTables that use it |
  | `pivotDelete` | `table` | Deletes the PivotTable. Its cells are emptied, and a cache no longer used is removed |
  | `link` | `range`, `url` (web page, file, `mailto:`) or `to` (location in the workbook: `Sheet2!A1`, a name), `display`, `tip`, or `off: true` | Inserts or replaces (Ctrl+K) and removes a hyperlink. As in Excel, replaces only the `hyperlink` of the same range in the sheet's `hyperlinks` (links that only overlap the range stay); `off: true` removes the links of the range (those that hold it or lie in it; those that only partly overlap it stay); with `exact: true`, only the link of exactly the range (removing from a selection of several areas: Excel removes only the links that lie in an area) (`url` is written to the sheet's relationships with `TargetMode="External"`; relationships no longer used are removed). Cell contents and formatting are not changed (the sheet preview sends the entry of the display string and, as Excel does, the cell style "Hyperlink" (`style` of `format`) as separate edits, and resets to Normal when removing a link) |
  | `note` | `at` (one cell), `text`, `author`, or `off: true` | Adds, edits, and deletes a note (comment). Rewrites the `comment` in the sheet's comments part (creating the part if absent), and for a new note adds a note frame to the VML drawing (hidden; as with Excel's "New Note", 128 × 79 pixels, starting 15 pixels in from the next column and one row up (for a cell in row 1, row 1); the anchor is computed from the sheet's column widths and row heights) (if absent, creates the VML drawing and the sheet's `legacyDrawing`, with shape numbers in a block not colliding with other VML drawings). Cells with threaded comments are refused (edit in Excel) |
  | `shape` | `shape` (`rect`, `roundRect`, `ellipse`, `triangle`, `rtTriangle`, `diamond`, `parallelogram`, `trapezoid`, `pentagon`, `hexagon`, `octagon`, `rightArrow`, `leftArrow`, `upArrow`, `downArrow`, `star5`, `heart`, `smileyFace`, `wedgeRectCallout`, `wedgeRoundRectCallout`, `wedgeEllipseCallout`, `textBox`, `line`, `arrow`; default `rect`), position ("Object position" below), `text`, `flipH` / `flipV`, `name` and `id` (its name and the number of the object; as Excel gives them when left out; the number only when the drawing does not have it). `shape` can also be another preset shape of Excel's Insert > Shapes (`flowChartProcess`, `snip1Rect`, `mathPlus`, `star12` and so on: the 111 kinds of `Shapes.AddShape` and those of later versions), or a connector of Lines: `doubleArrow` (a double arrow), `elbowConnector`, `elbowArrow`, `elbowDoubleArrow` (elbow), `curvedConnector`, `curvedArrow`, `curvedDoubleArrow` (curved); a vertical text box `verticalTextBox` (36 × 144 put with a click); or a freeform `freeform` (Curve, Freeform, Scribble: `points` holds 2 or more points `[x, y]` drawn, in pixels from the top left of what was drawn; `smooth: true` makes a curve through them, `closed: true` a shape back to the first point and filled; a shape with curved segments also gives `paths` (one), in the form of `paths` of `object`, and gets that shape; named "フリーフォーム: 図形 1" and so on) | Inserts a shape, text box, line, line arrow, or connector (Insert > Shapes). Appends to the end of the sheet's drawing part what Excel writes for a new shape (`twoCellAnchor`, the theme's `accent1` fill and line; a text box is white with a border and text at the upper left). If the sheet has no drawing, creates the drawing part (`xl/drawings/drawing<n>.xml`), relationship, content type, and the sheet's `<drawing>`. As in Excel, the name is the kind and number, like "Oval 1" (the object's number − 1; as in Excel, the object's number is the smallest free one of the drawing). `text` has one paragraph per line. If the size is omitted, it is the size Excel 2021 places on a click: 96 × 96 pixels (isosceles triangle 111.36 × 96, left/right arrows 102.72 × 50.88, up/down arrows 50.88 × 102.72, lines, line arrows and connectors a 96 × 96 diagonal, text box 144 × 36). `flipH` / `flipV` mean a line or connector drawn from right to left or bottom to top |
  | `picture` | `data` (base64; a `data:` URL is also accepted) or `file` (path), position, `name` and `id` (as `shape`'s) | Inserts a picture (PNG, JPEG, GIF, BMP; the format is determined from the file's leading bytes) (Insert > Pictures). Puts the picture at `xl/media/image<n>.<extension>`, adds the drawing relationship and the extension's content type, and adds it to the drawing as "Picture <n>" with "move with cells but don't size" (`editAs="oneCell"`) and a locked aspect ratio, as in Excel. If the size is omitted, it is the size obtained from the picture's resolution (PNG pHYs, JPEG JFIF, BMP; 96 dpi if absent and for GIF) converted to pixels at 96 dpi, as in Excel (if only one dimension is given, the aspect ratio is kept). Up to 64 MB |
  | `object` | `name` (object name) or `shape` (the shape number of a form control; 1025 for `_x0000_s1025`), and some of: position (move/resize), `rename` (the new name; one no other object of the sheet has. An ActiveX control's becomes its VBA name: letters, digits and `_`, starting with a letter. A form control kept in VML alone is written as Excel 2010 and later save it, which keeps its name), `text` (shape text), `textAnchor` (vertical text alignment; `t` top, `ctr` middle, `b` bottom), `textWrap` (whether text wraps inside the shape), `textOverflow` (whether text may overflow the shape, both ways; one way only with `horzOverflow` (`overflow` / `clip`) or `vertOverflow` (`overflow` / `clip` / `ellipsis`)), `textAutoFit` (whether the shape is resized to fit its text), `inset` (text margins; those to change of `{"left": 7.2, "top": 3.6, "right": 7.2, "bottom": 3.6}`; points), `fill` (`"#RRGGBB"`; `null` is no fill), `line` (line color; `null` is no line), `lineWidth` (line width; points), `shadow` (outer shadow; those to change of `color`, `transparency` (%), `blur` (points), `angle` (°), `distance` (points); `null` is none), `glow` (`color`, `transparency`, `size` (points)), `reflection` (`transparency`, `size` (%), `blur`, `distance`), `placement` (object positioning; `twoCell` move and size with cells, `oneCell` move but don't size with cells, `absolute` don't move or size with cells), `print` (print the object), `locked` (lock), `lockText` (lock text; shapes only), `rotation` (clockwise angle), `flipH` / `flipV` (flip), `crop` (cropping of a picture; those to change of `{"left": 10, "top": 0, "right": 25, "bottom": 0}`, in % of the picture's width or height; `null` removes it. The box keeps its size: give `width` and `height` too to keep the scale of the picture. Written to the `srcRect` of `blipFill`), `adjust` (adjustment values of a preset shape; name and value like `{"adj": 25000}`), `paths` (Edit Points of a freeform (`custGeom`): as many `{"w": width, "h": height, "c": [["M", x, y], ["L", x, y], ["C", x1, y1, x2, y2, x, y], ["Z"]]}` as the shape has paths, in pixels; each keeps whether its path was filled and stroked, and guides, handles and connection sites go; given with its position and size), `order` (`front` bring to front, `forward` bring forward, `backward` send backward, `back` send to back), `hidden` (hidden: `hidden` of a shape's `cNvPr`, `visibility:hidden` of a control's VML), `macro` (the macro it runs, written as given; an empty string or `null` for none), `delete: true` (delete). `id` (the number of an object of the drawing) can be given instead of `name` (a shape in a group too: it can be moved, resized, and changed in `text`, `rename`, `hidden`, `macro`, formatting and rotation, overflow, and `delete`; placement, print, lock, order and alternative text are refused, as they are the group's); `order` of a control moves its mirror in the drawing | Modifies and deletes a drawing object (shape, picture, chart, group; for one wrapped in `mc:AlternateContent`, the whole). Moving rewrites the anchor (`from`, `to`, `pos`, `ext`) and the shape's `xfrm`, and if the size is omitted, the current size is kept. Text applies only to shapes (`sp`) and replaces the paragraphs keeping the first paragraph's paragraph and character formatting. Vertical alignment, wrapping, margins, overflow, and resizing are written to the shape's (`sp`) `bodyPr` as `anchor`, `wrap` (`square` / `none`), `lIns`, `tIns`, `rIns`, `bIns` (EMU), `horzOverflow`, `vertOverflow`, and a child `a:spAutoFit` (another autofit, `normAutofit` or `noAutofit`, is removed) (for a shape without text, an empty `txBody` with center alignment is created). Fill and line are written to the shape's `spPr` in schema order (shape geometry, then fill, then `ln`) and take precedence over the shape's style (`style`) (fill for shapes and pictures; line for shapes, lines, and pictures; line color and width can be changed independently, and other children of `ln` such as arrowheads are kept). Positioning is written to the anchor's `editAs` (`twoCell` removes the attribute; `oneCellAnchor` and `absoluteAnchor` are rewritten as a `twoCellAnchor` at the current position), print and lock to the `clientData` `fPrintsWithSheet` and `fLocksWithSheet` (off is `"0"`, on removes the attribute), and text lock to the shape's (`sp`) `fLocksText`. As in Excel, after edits that change column widths or row heights (hide, unhide, and filtering too), anchors are rewritten so that `editAs="oneCell"` objects keep their size and `absolute` objects keep their position and size (for row and column insertion and deletion, `twoCell` moves and stretches, `oneCell` only moves, `absolute` stays). Effects are written to the `outerShdw` (`blurRad`, `dist`, `dir`, color `alpha`), `glow` (`rad`), and `reflection` (`stA`, `endPos`, `blurRad`, `dist`) of the `effectLst` in `spPr` (created after the fill and line if absent), with unspecified values taking the current ones (when newly applied, Excel's first style: shadow is Outer, Offset: Bottom Right; glow is 5 pt, Accent 1; reflection is Reflection (weak): Touching). `null` removes that effect (an empty `effectLst` is kept, so it takes precedence over the effect of the shape's style). Other effects (inner shadow, blur, 3-D, etc.) are kept. Shapes and groups with `effectDag` are refused. Rotation and flip go to `xfrm`'s `rot`, `flipH`, `flipV` (0° and no flip remove the attribute). Adjustment values are written to the `avLst` of `prstGeom` as `<a:gd name="adj" fmla="val 25000"/>` (replacing the one with the given name and keeping other adjustments; creating `avLst` if absent; non-preset shapes, pictures, groups, and charts are refused). As in Excel, the anchor of an object rotated 45°–135° or 225°–315° is the object's box rotated 90° about its center (width and height swapped) (`xfrm` is the pre-rotation box). The z-order is the order within the drawing, and the object's element is moved. Deleting also removes relationships used only by the object and parts no longer referenced from anywhere (pictures, charts and their style and color parts) and their content types. Chart formatting and rotation, group fill and line, and line fill are refused. Form controls can be moved, resized, and deleted, and changed in `text` (text of buttons, check boxes, option buttons, labels, group boxes), `link` (linked cell; `null` or empty unlinks), `items` (input range of list and combo boxes), `checked` (check boxes, option buttons), `selected` (number of the selected item in list and combo boxes; 0 is none; up to the number of cells in the input range), `value`, `min`, `max`, `step` (spin buttons, scroll bars), `page` (scroll bars), and for buttons `font` (`name`, `size`, `bold`, `italic`, `underline`, `strike`), `foreColor` (text color; `null` is automatic), `textAlign` (horizontal; `left`, `center`, `right`, `justify`, `distributed`), `textVAlign` (vertical; `top`, `center`, `bottom`, `justify`, `distributed`), `inset` (margins; points), `insetAuto` (automatic margins), for those with text (buttons, check boxes, option buttons, labels, group boxes) `lockText` (lock text), and for all form controls `placement`, `print`, `locked`, `altText` (alternative text) (fill, rotation, etc. are refused; settings not applicable to the kind are refused too). A button's font and alignment are written to the VML text box (the `text-align` of the `div`, one per line, and the `face`, `size` (1/20 pt), `color` of `font`, and `b`, `i`, `u`, `s`) and `x:TextHAlign` and `x:TextVAlign`, the property part's `textHAlign` and `textVAlign`, the `algn` of paragraphs and the character `rPr` (`sz`, `b`, `i`, `u`, `strike`, `solidFill`, `latin`, `ea`) in the copy in the drawing, and `bodyPr`'s `anchor`; margins to the VML `v:textbox`'s `inset` (points) and the shape's `o:insetmode` (`custom` / `auto`), and the copy's `bodyPr` `lIns`, `tIns`, `rIns`, `bIns`. Text lock is written to the VML `x:LockText` (off is `False`), the property part's `lockText` (on is `"1"`), and the copy's `fLocksText`; placement, print, lock, and alternative text are written to the sheet's `controlPr` and the VML as for ActiveX controls, and also to the copy's anchor `editAs` and `clientData` `fPrintsWithSheet` and `fLocksWithSheet`. Settings are written to both the VML `x:ClientData` (`FmlaLink`, `FmlaRange`, `Checked`, `Sel`, `Val`, `Min`, `Max`, `Inc`, `Page`) and the property part (`fmlaLink`, `fmlaRange`, `checked="Checked"`, `sel`, `val`, `min`, `max`, `inc`, `page`), and text to the VML text box (one `div` per line; keeping the first paragraph's formatting and font) and the copy in the drawing. It is refused unless minimum ≤ maximum, and if changing the range puts the current value outside it, the value is clamped to the range (a specified current value that is outside is refused). The state of a check box with a linked cell (`TRUE` / `FALSE`), the number of the selected item in a list or combo box, and the value of a spin button or scroll bar are also entered into the linked cell, just as when operating the control in Excel (since the cell's value is what the control displays). ActiveX controls (Microsoft Forms 2.0 ones) can also be moved, resized, and deleted, and changed in `text` (`Caption`; `Value` for text, list, and combo boxes), `checked` (`Value` of check boxes, option buttons, toggle buttons), `link` (`LinkedCell`), `items` (`ListFillRange` of list and combo boxes), `value`, `min`, `max`, `step` (`Position`, `Min`, `Max`, `SmallChange` of spin buttons and scroll bars), `page` (`LargeChange` of scroll bars), and properties (Microsoft Forms): `font` (those to change of `name`, `size` (points), `bold`, `italic`, `underline`, `strike`; not available for spin buttons and scroll bars), `foreColor` (text color), `backColor` (background color; both `"#RRGGBB"`, `null` is the kind's default color), `backStyle` (`opaque`, `transparent`), `enabled`, `wordWrap` (not for list and combo boxes), `autoSize` (not for list boxes), and the on-sheet settings `placement`, `print`, `locked`, `altText` (alternative text; empty clears it). The position rewrites the VML shape (`ObjectType="Pict"`), `<controls>`, the copy's anchor, and the control data's size (HIMETRIC). `Caption` and the like are written to the control data (the MS-OFORMS stream in `xl/activeX/activeX<n>.bin`; only when its records are in a readable form; pictures and fonts after the records are kept as they are) or the part's `ax:ocxPr` (`persistPropertyBag`), and `LinkedCell` and `ListFillRange` to the sheet's `controlPr` `linkedCell` and `listFillRange`. Fonts go to the `TextProps` after the data records (after the picture): `FontName`, `FontHeight` (twip), `FontEffects` (bold 1, italic 2, underline 4, strikethrough 8; also 700 / 400 for `FontWeight` if present), `ForeColor` and `BackColor` are OLE_COLOR (`0x00BBGGRR`; the default is, as Excel places on a sheet, the window color for text, list, and combo boxes, check boxes, option buttons, and labels, and the button color for the others (command buttons, toggle buttons, spin buttons, scroll bars), as system colors), and `BackStyle`, `Enabled`, `WordWrap`, `AutoSize` are written to bits of `VariousPropertyBits` (those in a `persistPropertyBag` are refused). Placement goes to the sheet's `controlPr` `anchor` `moveWithCells` and `sizeWithCells`, VML `x:MoveWithCells` and `x:SizeWithCells` (present when not moving or sizing), and the copy's anchor `editAs`; print and lock to `controlPr` `print` and `locked` (off is `"0"`) and VML `x:PrintObject` and `x:Locked` (off is `False`); alternative text to `controlPr` `altText`. Control data in `persistStorage` is not changed (refused). If there is a linked cell, the state, text, value of list and combo boxes, and value of spin buttons and scroll bars are also entered into the cell. Deleting also removes the control's part and data and the control's substitute picture (`controlPr` `r:id`, VML `v:imagedata`; those not used elsewhere). The control's substitute picture (what Excel shows when it cannot use ActiveX) is not redrawn. Renaming (which VBA code references by name) is not done. A shape in a group is moved in the group's coordinates (from the group's `chOff` and `chExt`) in its `xfrm`; when it goes out of the group, as in Excel, the `chOff`, `chExt`, `off` and `ext` of the groups that hold it and the anchor of the outermost group grow. Deleting a shape in a group also deletes the groups it was the last shape of (the outermost one with its anchor). Embedded objects are refused (do it in Excel). If several objects have the same name, the first one is used (choose another with `find`). Changes are applied in this order: position and text, formatting and rotation, z-order |
  | `duplicate` | `name` or `find` (below), position (by default 12 points right of and below the original), `rename` | Duplicates a shape, picture, line or group (Excel's Duplicate / `Shape.Duplicate`). The copy is added last in the drawing (in front). Its object number is the smallest free one, as in Excel (for the shapes of a group too; connectors joined to shapes of the copy are joined to their copies). As in Excel, a name Excel gave ("正方形/長方形 1") becomes the kind's name with the copy's number ("正方形/長方形 4"); any other name is kept (two objects then have the same name). `rename` names the copy. Controls, charts and SmartArt are refused (do it in Excel) |
  | `find` (`object`, `duplicate`) | `name`, `text`, `at`, `in`, `nth` | Chooses the object by what it shows instead of its name (when names are the same, as for the copied shapes of a report). `name`: the name (case-insensitive), `text`: a string in the text of a shape or a control, `at`: the cell its top left corner is in, `in`: a range that cell is in, `nth`: which of those that match (in the drawing's order, from 1). The object matching all that is given is found in the workbook as the edits before left it. None matching is an error; several without `nth` is an error that lists them (name, top left cell, text). The shapes of a group cannot be chosen |
  | `control` | `control` (`button`, `checkBox`, `optionButton`, `label`, `groupBox`, `listBox`, `comboBox`, `spinner`, `scrollBar`; default `button`), position, `text` (displayed text; default is the name), `macro` (`Module1.run`), `link` (linked cell; `$B$2`, `Sheet2!$A$1`), `items` (range of items for list and combo boxes), `checked`, `value`, `min`, `max`, `step`, `page` (spin buttons, scroll bars; 0–30000), `horizontal` (horizontal scroll bar), `font` (text font; `{"name": "Yu Gothic UI", "size": 10}`; default is the workbook language's system UI font at 10pt: Yu Gothic UI 10pt in a Japanese workbook, Segoe UI 10pt otherwise (not Excel's own MS PGothic / Calibri 11pt). A workbook is Japanese when the first font of its styles (its standard font) is a Japanese face or has character set 128. Notes (`note`) likewise get MS P Gothic 9pt or Tahoma 9pt), `name` and `shape` (its name and shape number; as Excel gives them when left out; the number only when the sheet does not have it) | Inserts a form control (Developer > Insert > Form Controls). For those with text (buttons, check boxes, option buttons, labels, group boxes), `font` becomes the VML text box's `font` `face` and `size` (1/20 pt) and the copy's `rPr` `sz`, `latin`, `ea` in the drawing. A control inserted in the sheet preview uses 10pt of the system UI font (Windows' SystemFonts.MenuFont; on Japanese Windows 10 and later, Yu Gothic UI), as the form designer does. A control is stored split across the VML drawing's shape (`x:ClientData`) in the sheet, the entry in the sheet's `<controls>` that Excel 2010 and later save, the property part (`xl/ctrlProps/ctrlProp<n>.xml`), and a hidden copy in the drawing (`a14:compatExt`). A new control is written in all four places (the form of Excel 2010 and later). The controls of a sheet kept in VML alone (as Excel 2007 and XlsxWriter write them) are written so too when a control of the sheet is inserted, changed or deleted (named as Excel names them when it saves them, in English: `Button 1`, `Check Box 3`, ...): Excel 2021 writes a sheet's controls so whenever it saves it, whatever was changed. If there is no VML drawing, one is created with a block of shape numbers that does not collide with other VML, and the sheet's `<legacyDrawing>` is added. The shape number is in the last block of the VML drawing, after other shapes, controls, and drawing objects. As in Excel, the name is "Button 1", "Check Box 2", … (the kind and the number within the shape-number block). If the size is omitted, it is the size Excel places on a click. The default maximum of a spin button is 30000, as in Excel (100 for a scroll bar), and buttons, labels, and spin buttons move and size with cells. If there is a linked cell, the `checked` of a check box and the `value` of a spin button and scroll bar are also entered into that cell (since the control displays the cell's value). Moving (position in `object`) rewrites the VML `x:Anchor` and `style`, the `<controls>` anchor, and the copy's anchor together, and deleting (`delete` in `object`) removes the VML shape, the `<controls>` entry (the whole `<controls>` if it was the last one), the property part with its relationship and content type, and the copy |
  | `activeX` | `control` (`commandButton`, `comboBox`, `checkBox`, `listBox`, `textBox`, `scrollBar`, `spinButton`, `optionButton`, `label`, `toggleButton`; default `commandButton`), position, `name` (the control's name; starts with a letter, letters, digits, and `_`, up to 40 characters; default, as in Excel, is `CommandButton1` etc., the kind's name with a number that collides with no object name on the sheet), `text` (`Caption`; default is the name; `Value` for text boxes and combo boxes; cannot be specified for list boxes, scroll bars, and spin buttons), `font` (`name`, `size` (points), and an optional `charset` (character set; default is Shift_JIS, 128, in a Japanese workbook and 0 otherwise); default is Yu Gothic UI 10pt in a Japanese workbook and Segoe UI 10pt otherwise; not used for spin buttons and scroll bars) | Inserts an ActiveX control (Microsoft Forms 2.0) (Developer > Insert > ActiveX Controls). It is written in the form in which Excel 2010 and later save a control placed on a sheet: the control part (`xl/activeX/activeX<n>.xml`; `ax:classid` is the kind's CLSID, `ax:persistence="persistStreamInit"`), the data (`activeX<n>.bin`) its relationship (`activeXControlBinary`) points to (the CLSID followed by an MS-OFORMS control stream: records of `CommandButton`, `MorphData`, `Label`, `SpinButton`, `ScrollBar`. `VariousPropertyBits`, and for `MorphData` the `DisplayStyle`, colors, and combo box and list box settings are those of a new control (the same as what `ras-form` writes for a new control). `Caption` (for check boxes, option buttons, toggle buttons, `Value` is set to `0`) and the size (HIMETRIC) are written, and for those with `TextProps`, `font`; the default is the system UI font at 10pt, as in the form designer (Yu Gothic UI in a Japanese workbook, Segoe UI otherwise; the VBA editor's MS UI Gothic 9pt looks different from the rest of the sheet in Excel 365 once the control is clicked). Those inserted in the sheet preview are also 10pt (the system UI font in VS Code, Yu Gothic UI in the playground)), the content types (an `Override` of `application/vnd.ms-office.activeX+xml` for the part; for the data, a `Default` of `application/vnd.ms-office.activeX` if there is no `Default` for extension `bin`, or an `Override` if `bin` is for the VBA project), the sheet's `<controls>` entry (an `mc:AlternateContent` with `Requires="x14"` containing `controlPr` (`defaultSize="0" autoLine="0" autoPict="0"`) and the anchor (`moveWithCells="1"`), and in `mc:Fallback` the `control` that Excel 2007 reads. If there is no `<controls>`, it is created at the schema position. If `<controls>` is inside an `mc:AlternateContent` and its `mc:Fallback` also has `<controls>`, the entry is added there as well) and its relationship (`control`), and the VML drawing's shape (`ObjectType="Pict"`, `id` is the control's name, `o:spid` is the shape number, `x:SizeWithCells`, `x:CF`, `x:AutoPict`; the VML drawing and shape numbers are the same as for form controls). The hidden copy in the drawing and the control's substitute picture (`controlPr` `r:id`, VML `v:imagedata`) are not written. When the size is omitted, command buttons and toggle buttons are 96 × 32 px, list boxes 96 × 72 px, scroll bars 17 × 96 px, spin buttons 17 × 32 px, and the others 96 × 24 px. An inserted control, like existing ActiveX controls, can be moved, resized, deleted, and have its properties changed with `object`, is drawn in the grid (with the kind in `activex`), and is also included in the compiler's list of controls (§12.2.1). It is refused if an object with the same name exists on the sheet |
  | `sheet` | `action` (`add`, `copy`, `remove`, `rename`), `sheet` (for `add`, the sheet after which the new sheet is placed; for others, the target sheet), `name` (tab name; `add`, `rename`; if omitted for `copy`, `<original name> (2)`), `codeName` (code name for `add`, `copy`; default is the first free `Sheet<number>`) | Inserts, makes a copy of, deletes, and renames sheets (right-click on a sheet tab). Rewriting the workbook file is the same as `ras sheet` (§14.16) (references in formulas and defined names are rewritten too), and the files in `objects/` are not changed |
  | `tabColor` | `color` (`"#RRGGBB"`; `null` is no color) | Sheet tab color. Rewrites the sheet's `sheetPr` `tabColor` (`rgb="FFRRGGBB"`) (creating `sheetPr` if absent) |
  | `conditional` | `range` (several ranges separated by spaces or `,`; for `clear`, the whole sheet if omitted), `type`, settings per type, `format`, `stop`, `clear` | Conditional formatting (Home > Conditional Formatting). `type`: `cellIs` (`operator`: `between`, `notBetween`, `equal`, `notEqual`, `greaterThan`, `lessThan`, `greaterThanOrEqual`, `lessThanOrEqual`; one value in `values` (two for `between` and `notBetween`); as in Excel's dialog, a leading `=` makes it a formula, numbers are numbers, and anything else is a string), `expression` (`formula`), `containsText`, `notContainsText`, `beginsWith`, `endsWith` (`text`), `containsBlanks`, `notContainsBlanks`, `containsErrors`, `notContainsErrors`, `duplicateValues`, `uniqueValues`, `top10` (`rank` (default 10), `bottom`, `percent`), `aboveAverage` (`below`, `equal`, `stdDev` (1 to 3 standard deviations above (below with `below`))), `timePeriod` (`period`: `today`, `yesterday`, `tomorrow`, `last7Days`, `thisWeek`, `lastWeek`, `nextWeek`, `thisMonth`, `lastMonth`, `nextMonth`), `dataBar` (`colors` with one color. `solid`: solid fill (default is gradient), `barBorder`: border color (`false` for no border; if omitted, gradients get a border of the same color as the bar and solid bars no border), `direction`: bar direction (`context`, `leftToRight`, `rightToLeft`), negative values and axis settings (`negativeFill`, `negativeBorder`: fill and border color of negative bars (default red), `negativeFillSame`, `negativeBorderSame`: same color as positive bars, `axis`: axis (`automatic`, `middle`, `none`), `axisColor`: axis color (default black))), `colorScale` (`colors` with 2–3 colors: minimum, (midpoint (50th percentile),) maximum), `iconSet` (`icons`: an icon set such as `3Arrows`, `3TrafficLights1`, `4Rating`, `5Quarters`—the 17 kinds of Excel 2007 plus Excel 2010's `3Stars`, `3Triangles`, `5Boxes`—, `reverse`, `iconOnly`). The thresholds of data bars (`barOnly`: show bar only), color scales, and icon sets are `thresholds` (`[{ "type": "num", "value": 10, "gte": true }, ...]`. `type`: `auto` (automatic, for data bars), `min` (minimum), `max` (maximum), `num` (number), `percent` (percent), `percentile` (percentile), `formula` (formula). `value` is a number or a formula starting with `=` (percent and percentile are 0–100). Data bars take two (minimum and maximum), color scales the same number as colors (the middle ones other than `min` and `max`), icon sets as many as icons, starting from the smallest icon (the first is the start of the smallest icon; `gte`: false makes it ">"). If omitted, Excel's defaults apply (data bars automatic, color scales minimum and maximum with the midpoint at the 50th percentile, icons divided equally by percent)). `format` (required except for data bars, color scales, and icon sets; as in the "Format Cells" of an Excel rule, items not specified stay as the cell's formatting): `numberFormat` (number format code), `color` (font color) and `fill` (background color) (`"#RRGGBB"`), `bold`, `italic`, `strike` (`true`; `false` removes it from the cell's formatting), `underline` (`single`, `double`, `singleAccounting`, `doubleAccounting`, `none`; `true` is `single`), `pattern` (pattern kind: `darkGray`, `mediumGray`, `lightGray`, `gray125`, `gray0625`, `darkHorizontal`, `darkVertical`, `darkDown`, `darkUp`, `darkGrid`, `darkTrellis`, `lightHorizontal`, `lightVertical`, `lightDown`, `lightUp`, `lightGrid`, `lightTrellis`) and `patternColor` (pattern color), `borders` (per-side borders `{ "left": { "style": "thin", "color": "#RRGGBB" }, "bottom": "dashed", ... }`; sides are `left`, `right`, `top`, `bottom`; lines are `thin`, `hair`, `dotted`, `dashDotDot`, `dashDot`, `dashed`; omitting the color means automatic), `border` (`"#RRGGBB"`: thin line on all four sides). The format of rules is also returned with the same keys in the `conditionalRules` list. As in Excel, a `cfRule` (priority 1; existing rules are each lowered by one) is added to the sheet's `<conditionalFormatting>`, and the format to `<dxfs>` in `xl/styles.xml`. Rules for text, blanks, errors, and dates also get the formula Excel writes (referencing the top-left cell of the range). As in Excel 2010 and later, data bars write their appearance (fill, border, automatic, bar direction, negative values and axis) to the sheet's `extLst` as an `x14:cfRule`, linked by `x14:id`. Excel 2010 icon sets (stars, triangles, boxes) are written only to `extLst`. `"clear": true` is "Clear Rules": removes the range's cells from the rule's range (`sqref`; also the `xm:sqref` of Excel 2010 rules in `extLst`), and deletes rules that have no cells left |
  | `conditionalRules` | `rules` (array of rules, highest priority first) | Manages conditional formatting rules. Reorders the sheet's rules in the order of `rules` (priorities 1, 2, …) and deletes rules not in `rules`. Each element: `id` (an existing rule; `m<n>` that the grid data's `condRules` holds in priority order (the order of the sheet's `cfRule`) or `x<n>` (rules only in Excel 2010's `extLst`)), `range` (changes what it applies to), `stop` (stop if true), and `type` with the same settings as `conditional` (rewrites the rule; without `id`, it is a new rule and needs `range`). Rules that are kept stay as the original XML (only `priority`, `stopIfTrue`, `sqref` are rewritten), and a `<conditionalFormatting>` is written per rule. Rules that are half in `extLst` (data bars, etc.) and rules only in Excel 2010 have `xm:sqref` and `priority` rewritten to match, and are deleted together when the original rule is deleted |
  | `name` | `name`, `ref` (reference range; `=Sheet1!$A$1:$B$5`, constant, formula), `scope` (sheet name; omitted or null for the workbook), `comment`, `old` (`{ name, scope }`: the name to change), `delete` | Defined names (Formulas > Name Manager, Define Name). Without `old`, a new name (an error if the same name exists for the same scope, if the name is unusable, or if the reference range is unreadable); with `old`, changes that name to `name`, `ref`, `comment` (the range is unchanged; renaming also rewrites formulas that use the name to the new name); `delete: true` deletes `name` (scope `scope`). Rewrites `definedNames` in `xl/workbook.xml` and makes Excel recalculate formulas when it opens the file |

* **Object position (`shape`, `picture`, `object`):** `range` (`B2:D6`; exactly overlays the cells of the range), or `at` (one cell) with `dx` and `dy` (pixels from the cell's top-left) and `width` and `height` (pixels). Pixels are the size the grid draws at 100%, converted from column widths and row heights to an anchor (cell and offset within the cell; EMU).
* **Meaning of edits:** The edits themselves are done by the Excel stand-in (§14.10.8, `crates/ras-workbook`). Inserting and deleting rows, columns, and cells re-targets references in formulas and defined names on all sheets, and inserted rows and columns get the formatting of the previous row or column, as in Excel. Formulas that depend on edited cells, including those on other sheets, are recalculated and their values written to the file. Edits that Excel refuses, such as moving only part of a merged cell or array formula, or an insertion that pushes non-empty cells off the sheet, are errors and change nothing.
* **Writing:** The file is not saved from the stand-in's workbook (saving with spreadsheet-core would drop what it does not hold (the VML of form controls, etc.; spreadsheet-core's README) and change how what it does hold is written). The loaded workbook and the edited workbook are compared cell by cell (formulas, values, formatting), and **only the changed cells** are written back into the original file's sheet XML. Everything else (the VBA project, shapes and pictures, styles, shared strings, unchanged sheets) is left as the original bytes, part by part.
  * Cells that did not change are written as the original XML except for the address, even if their position changed through row and column insertion or deletion (shared strings, rich text, format numbers). For a cell whose only change is formatting, only the format number (`s`) is rewritten. Newly written strings are inline strings (`t="inlineStr"`). Rich text writes, for each `r` of the inline string, an `rPr` (`rFont`, `charset` (128 for non-ASCII names such as Japanese), `b`, `i`, `strike`, `color`, `sz`, `u`, `vertAlign`, in schema order). Copying, moving, and sorting rich-text cells (when formatting is pasted too) carries the per-character formatting along.
  * Formatting uses the original file's `xf` numbers. Formatting that the file lacks is added to `xl/styles.xml`: a format that differs only in number format (such as entering a date) is the original `xf` with the number format attached. Others (formats with changed font, fill, border, or alignment) are made by having spreadsheet-core write a workbook of only cells with that format, and copying the resulting `xf` and the fonts, fills, and borders it points to onto the end of the original styles (reusing an element with identical content if one exists). The numbers of existing `xf`s, cell styles, and differential formats (`dxf`) do not change.
  * Column width, hidden state, and formatting rewrite only the relevant columns of `<cols>`, and row height, hidden state, and formatting only the attributes of `<row>` (other attributes such as outline are kept). Filters rewrite `<autoFilter>` (for conditions the stand-in only preserves, such as filtering by color or icon, the original element is kept) and add, fix, or remove the filter range's name (`_xlnm._FilterDatabase`). Rows hidden by a filter become `<row hidden="1">`.
  * Formulas the stand-in cannot calculate (formulas that call VBA functions, references to external workbooks, etc.; §14.10.8) keep the file's formula as it is (the value is what was saved). On insertion and deletion, their references are re-targeted too. They disappear only when overwritten or cleared.
  * Shared formulas (the form in which Excel stores copied formulas) are expanded into per-cell formulas when that sheet is rewritten. Dynamic array formulas are written, when newly entered, as array formulas (`t="array"`) (existing ones keep `cm`).
  * The calculation chain (`xl/calcChain.xml`) is deleted and `fullCalcOnLoad="1"` is written to `calcPr` (Excel recalculates when it opens; the written values are the stand-in's calculation results).
  * Edits to shapes and pictures (`shape`, `picture`, `object`) do not rewrite cells. They rewrite only the sheet's drawing part (created if absent) with its relationships, content types, and picture parts, and, when a drawing is newly created, the sheet's `<drawing>`.
* **What follows insertions and deletions:** The sheet's column widths and formatting (`cols`), row heights, merged cells, conditional formatting, data validation, filters (including filtered columns), sort ranges, hyperlinks, protected ranges; the extension (`extLst`) conditional formatting, data validation, and sparklines; defined names (including built-in names such as print areas); table ranges (row count changes); notes and threaded comments (they move with the cell and are removed when the cell is removed); anchors of shapes, pictures, charts, and controls (for insertion and deletion of whole rows and columns, following the object's "Move and size with cells" setting); the linked cells of form controls and ActiveX controls; chart series references; the places of PivotTables and the source data range of their caches; and the conditional formatting and data validation formulas on other sheets.
* **What file rewriting cannot do (reported as an error, directing you to do it in Excel):** inserting or deleting columns across table columns, and deleting a table's heading row or a whole table. Up to 200,000 cells can be entered at a time.
* **PivotTables:** Inserting and deleting above (to the left of) a PivotTable moves it. Inserting or deleting that would move only part of a PivotTable, and deleting a range that holds one, are errors, as in Excel (move the PivotTable, or delete it with `pivotDelete`, first).
* **Safety:** Before writing, the rewritten file is read back with the Excel stand-in, and it is verified that the presence and values of cell formulas match the edited workbook (if they do not match, it is an error and the file is not changed). Writing is the same as §14.9.3 (write alongside, then replace; for the project's workbook, the previous file is kept in `build/backup/`). A workbook open in Excel (an owner file `~$Book.xlsm` exists, or it cannot be opened for writing) is not rewritten and is an error. An edit that changes nothing (entering the same value) does not write the file.
* **`-o <file>`:** Writes the rewritten workbook to another file and leaves the original workbook unchanged. **`--view`:** Prints the grid of the rewritten workbook (the same HTML as `ras book view --stdout`) to standard output.
* **Exit code:** 0 on success; 1 for an edit that cannot be done or a workbook open in Excel (the reason goes to standard error); 2 if the workbook cannot be read.
* **The editor's sheet preview:** The workbook files shown by "RAS: Show Workbook in Sheet Preview" and "RAS: Show Sheet Preview" can be edited in the sheet preview (result workbooks under `build/` and the display during debugging are read-only). The page sends operations to the extension as the edits above (`{ type: "edit", ops: [...] }`), and the extension runs `ras book edit <workbook> --ops-file - --view --editable` and redraws the page with the returned HTML (keeping the selection, scroll position, and displayed sheet). The reason an edit cannot be done is shown below the sheet preview. The HTML file that `ras book view` creates (opened in a browser) is read-only.
  * Selection: click, Shift+click, or drag for a cell range; row numbers and column headings for whole rows and columns; the top-left corner for everything. Arrow keys, Tab, Enter, Home, Ctrl+Home, Ctrl+arrows (edge of data), PageUp / PageDown, Ctrl+A. A merged cell is treated as one cell. Ctrl+click and Ctrl+drag add ranges (multiple separate ranges; formatting, clearing, Ctrl+Enter input, and hiding rows and columns are done per range, and the status bar counts all ranges; whole rows or whole columns in several separate places are inserted and deleted together; copy, paste, inserting and deleting cells, sort, merge, and the like give "That command cannot be used on multiple selections." as in Excel).
  * Move and copy: dragging the border of the selection (cells) moves (`move`), and with Ctrl held copies (`copy`). When moving onto cells that have data, it asks "There's already data here. Do you want to replace it?".
  * Per-character formatting: while entering or editing a cell (except formulas), select some characters and use the ribbon's font name, font size, increase/decrease size, bold, italic, underline, font color, Ctrl+B / Ctrl+I / Ctrl+U / Ctrl+5 (strikethrough), or Ctrl+1 (a Format Cells with only Font: font name, style, size, underline, color, strikethrough, superscript, subscript) to set formatting on just those characters (`runs` of `set`). Setting it without selecting characters becomes the formatting of the characters typed next. Typed characters take the formatting of the character before the caret, as in Excel. A string with formatting can be edited with F2 or double-click keeping per-character formatting (also when editing in the formula bar), and typing over it makes an unformatted string. While editing, the ribbon buttons show the formatting of the character at the caret. Starting with `=` does not use per-character formatting (formula entry).
  * Entry: typing starts entry by overwriting; F2, double-click, or the formula bar edit the current contents. Enter confirms and moves down, Tab moves right (Shift reverses), Ctrl+Enter enters into all selected cells, Alt+Enter inserts a line break in the cell, Esc cancels. Ctrl+; enters today's date and Ctrl+: the current time (while editing, at the caret position).
  * Function autocomplete: while entering a formula, it lists functions (those the Excel stand-in can calculate) and defined names starting with the word being typed; choose with ↑↓ and insert with Tab (functions also get `(`). It shows the arguments of the function at the caret (`VLOOKUP(lookup_value, table_array, ...)`; argument names are in English) and bolds the current argument.
  * Formula references: for input beginning with `=`, `+`, or `-`, when the caret is after an operator, `(`, `,`, `:`, or a space, clicking a cell, row number, or column heading inserts that reference (drag or Shift+click for a range; a merged cell gives the merged range), and during entry (not F2 editing) arrow keys move the reference from the active cell (Shift for a range, Ctrl for the edge of data). While you keep using click or arrows, the same reference is replaced; typing a character ends it. F4 cycles the `$` of the reference at the caret in the order A1 → $A$1 → A$1 → $A1 (for whole rows and columns, with and without $). The references of the formula being entered are shown in the grid with color-coded frames (the one being inserted is dotted).
  * Data validation: the list button (Alt+↓) shows the list of values and enters the chosen one. A value not in the list (formulas excepted) cannot be entered in a list cell whose error alert style is "Stop" (a message is shown and entry continues; Excel's "Retry"). The "Warning" and "Information" styles are entered without checking. Paste is not checked (as in Excel).
  * Replace (Ctrl+H, "Replace" in Find): the matching part is replaced with the "Replace with" string and re-entered into the cell's formula (for value cells, the entered content) (`set`). "Replace" replaces if the active cell matches and then finds the next; "Replace All" replaces all matching cells in one edit (undoable in one step).
  * Delete / Backspace clear formulas and values. Ctrl+C / Ctrl+X / Ctrl+V copy, cut, and paste (cells copied in the grid are `copy` / `move`; text from other applications is pasted as `values`, split by tabs. Copied cells also go to the clipboard as tab-separated text of the displayed values). Ctrl+D / Ctrl+R copy down and right. Cells copied in the grid are pasted as `pasteSpecial` via right-click "Paste Values" and "Paste Special…" (Ctrl+Alt+V; paste, operation, skip blanks, transpose).
  * Insert and delete: Ctrl++ (Ctrl+Shift+;) and Ctrl+-, or the right-click menu (cut, copy, paste, insert, delete, clear formulas and values). If whole rows or columns are selected, those rows or columns are used; if cells are selected, the same dialog as Excel (shift cells right, shift cells down, entire row, entire column) chooses the direction. With several separate rows (or several columns) selected, they are inserted or deleted from the last one to the first (one edit, undone in one step).
  * Ribbon (above the formula bar. The same tabs, groups, and button layout as Excel's ribbon. Double-clicking a tab collapses it. On a page that cannot be edited, buttons that edit are disabled and it starts collapsed):
    * Home: Undo (undo and redo), Clipboard (Paste; the ▾ offers Paste Values, Paste Formatting, Transpose, and Paste Special…; Cut, Copy), Font (font name (the ▾ lists the fonts installed on the system. In VS Code the extension gets them from the OS (PowerShell `InstalledFontCollection` on Windows, `NSFontManager` on macOS, `fc-list` on Linux); in the playground via the browser's Local Font Access API, which asks permission the first time the list is opened. If it cannot be obtained, the main Office fonts are used. A name can also be typed), font size, increase and decrease font size, bold, italic, underline, borders (bottom, top, left, right, no border, all borders, outside borders, thick outside borders; the button is the last border chosen), fill color, font color (the button is the last color chosen)), Alignment (top, middle, bottom, align left, center, align right, wrap text, merge & center; the ▾ offers merge across, merge cells, unmerge cells), Number (number format (General, Number, Comma, Currency, Percentage, Date, Time, Text), currency format, percent style, comma style, increase / decrease decimal places), Cells (Insert, Delete: cells…, sheet rows, sheet columns. Format: row height…, AutoFit row height, column width…, AutoFit column width, hide / unhide rows / columns), Styles (Conditional Formatting: split into submenus as in Excel, and each "More Rules…" opens a new formatting rule of that kind. Highlight Cells Rules (greater than, less than, between, equal to, text that contains, a date occurring, duplicate values), Top/Bottom Rules (top and bottom 10 items and 10%, above and below average), Data Bars (6 colors each of gradient fill and solid fill), Color Scales (12 kinds), Icon Sets (20 kinds, in the same groups (directional, shapes, indicators, ratings) and order as Excel; icons are drawn in Excel's colors and shapes, as in the cell), New Rule… (rule types with the same names and order as Excel (Format all cells based on their values (format style: 2-Color Scale, 3-Color Scale, Data Bar, Icon Sets; the type of minimum, midpoint, and maximum (also Automatic for data bars), value, and color; Show Bar Only, bar appearance (gradient fill, solid fill, and color; no border, solid border, and color; Negative Value and Axis… (fill and border color of negative bars, axis settings and color dialog), bar direction), icon style (chosen from a list of icons in the same order as Excel's dialog), Reverse Icon Order, Show Icon Only), Format only cells that contain (cell value, specific text, dates occurring, blanks, no blanks, errors, no errors), Format only top or bottom ranked values, Format only values that are above or below average (also 1–3 standard deviations above and below), Format only unique or duplicate values, Use a formula to determine which cells to format), with their settings, preview, and Format… (Format Cells: font (style, underline, color, strikethrough), border (none, outline and color), fill (background color), clear). With "Applies to", which Excel lacks, you can specify the cells to apply the rule to (default is the selection; it can also be changed when editing a formatting rule). The format of simple dialogs such as Highlight Cells Rules is one of Excel's default 6 kinds or Custom Format… (Format Cells). Choosing icons one by one and the number format of a format cannot yet be specified), Clear Rules (from selected cells, from the entire sheet), Manage Rules… (the same dialog as Excel. Show formatting rules for (current selection, this worksheet), New Rule, Edit Rule (also by double-click), Delete Rule, ▲▼ to change priority, per-rule format preview, applies-to, and stop if true. When editing data bars, color scales, and icon sets, the threshold type (minimum, maximum, number, percent, formula, percentile) and value, and the icons' ">=" and ">" are also specified. OK writes everything as `conditionalRules` edits. Of the rules only in the Excel 2010 and later format, icon sets with individually chosen icons and the like cannot be edited, only deleted, moved, and have their applies-to changed). It is an edit of `conditional`. One rule is applied to all the selected ranges), Editing (Fill: down, right. Clear: all, formats, formulas and values. Sort & Filter: sort A to Z, Z to A, Custom Sort… (a dialog sorting by multiple columns. Add and delete levels, whether to use the first row as headers), Filter (Ctrl+Shift+L), Clear. Find & Select: Find…, Replace…, Go To…). Buttons show the formatting of the active cell. As in Excel, strikethrough is not on the ribbon and is toggled with Ctrl+5.
    * Insert: Tables (Table), Illustrations (Pictures, Shapes), Controls (on an editable page. You choose from the 9 kinds of form controls and draw by dragging on the sheet, like shapes (a click gives the default size; a scroll bar drawn wide is horizontal). ActiveX controls, 10 kinds (`activeX`), can be drawn the same way. In Excel they are under "Insert" on the Developer tab. Since opening in VS Code is for development anyway, no Developer tab is provided), Text (Text Box), Links (Link), Comments (New Note, Edit Note, Delete Note), Symbols and special characters.
    * Shape Format (appears only while a shape, picture, chart, or control is selected): Shape Styles (Shape Fill, Shape Outline; the button is the last color chosen, the ▾ offers colors, none, `#RRGGBB`, and for outlines weights of 0.25–6 pt too), Arrange (Bring Forward / Bring to Front, Send Backward / Send to Back, Selection Pane (Alt+F10 opens and closes it too; a list of the sheet's objects in the right pane, front-most at the top, a group opened by its ▾ to list the objects in it; click to select (an object in a group selects the group, the pane acting on that object), the eye button shows or hides one (hidden objects are not drawn on the sheet and are listed dimmed), Show All and Hide All, ▲▼ and dragging change the stacking order within a level (not of controls), double-click or F2 renames, ↑↓←→ and Enter operate it), Align: Align Left, Align Center, Align Right, Align Top, Align Middle, Align Bottom (when two or more are selected; aligned to the edge or center of the whole selection, using the rotated outer frame as it appears), Distribute Horizontally / Vertically (when three or more are selected; the objects at the ends stay put and the spacing is made equal), Snap to Grid (while on, the sides you moved by moving or resizing snap to the nearest cell gridline; dragging with Alt held also snaps), Rotate: Rotate Right 90°, Rotate Left 90°, Flip Vertical, Flip Horizontal, More Rotation Options (rotation in the right pane)), Size (height and width in cm; ▴▾ and ↑↓ change by 0.1 cm; the button at the lower right opens the format in the right pane), Code (for the project's workbook: View Code. Opens or registers the event code of the selected shape or control). Buttons for changes that cannot be done (line fill, chart formatting and rotation, control formatting, rotation, and z-order) are disabled. It hides when the selection is cleared, and the next time something is selected it returns to the same tab. Shapes and controls can be multi-selected with Ctrl / Shift+click (also in the Selection Pane list; click a selected one to remove it), and moving by dragging or arrow keys, Delete, fill, outline, rotation, z-order, and size apply to all selected (those that cannot are skipped).
    * Formulas: Formula Auditing (Show Formulas. Ctrl+` / Ctrl+Shift+@), Defined Names (Name Manager (Ctrl+F3. A list of name, value, refers to, scope, and comment; New, Edit, Delete, and changing the Refers to of the chosen name. OK writes as `name` edits), Define Name (name, scope, comment, refers to). Renaming also rewrites formulas that use the name).
    * Data: Sort & Filter (sort A to Z, Z to A, Sort, Filter, Clear), Queries & Connections (Edit Links: the workbooks the workbook links to with their status (OK, Unknown, Error: Source not found); Update Values, Change Source (a path typed), Break Link (after asking); written as `externalLink` edits).
    * View: Zoom (Zoom, 100%, Zoom to Selection), Window (Freeze Panes: freeze, freeze top row, freeze first column, unfreeze; Split: splits above and to the left of the selected cell, and pressed again takes the split away (`split`). The grid is not shown split).
  * Shapes and pictures: In Insert, "Shapes" lets you choose a kind (lines, rectangles, basic shapes, block arrows, stars, callouts) and draw by dragging on the sheet (`shape`; a click alone gives the default size. Shift keeps width and height equal and snaps lines to horizontal, vertical, and 45°. Esc cancels). "Text Box" asks for the text after drawing. "Pictures" lets you choose a file and inserts it at the active cell's position (`picture`; a picture larger than the window is scaled down to fit). Pasting a clipboard image with no text (such as a screenshot) with Ctrl+V also inserts it at the active cell's position. "Curve" makes a curve through the points clicked and "Freeform" a polyline with a vertex at each click; a double-click (Enter) ends it, a click on the first point closes it (Shift for steps of 45°). Dragging in "Freeform" pulls out direction lines from that vertex toward the mouse (and the same length on the other side), as Illustrator's Pen tool does, and the segment from the previous vertex becomes a curve (written as `C` segments in the `paths` of `shape`). While drawing, Ctrl+Z / Ctrl+Y (Ctrl+Shift+Z) undo and redo the last vertex. "Scribble" draws the path dragged. An inserted shape or picture is selected.
  * Editing shapes, pictures, and charts: A selected object moves by dragging (with Shift, only horizontally or vertically) and is resized with the 8 handles around it (for pictures, the corners keep the aspect ratio; for shapes, Shift keeps it). Arrow keys move it 1 pixel (10 pixels with Ctrl), Delete / Backspace deletes it, and F2, Enter, double-click (for shapes whose events cannot be opened), or right-click "Edit Text…" changes its text (`object`; the right pane's Text). Dragging the round handle at the top rotates it (in 15° steps with Shift), and Alt+→ / Alt+← rotate in 15° steps. Preset shapes (rounded rectangles, arrows, callouts, arcs, smiley faces, etc.; those with adjustment handles in the ECMA-376 definition) show yellow adjustment handles, and dragging them changes the shape (`adjust` of `object`). During a drag, the shape itself is changed to the new form to show it (the handle moves too). The handle's position, and the adjustment value that brings the handle closest to the mouse position, are found by the page evaluating the definition's guide formulas (adjustment values are clamped to the handle's minimum–maximum). For a rotated object, the selection frame and handles rotate too, and side handles resize along the object's sides (the opposite side does not move). The right-click menu has "Format Shape", "Bring to Front", "Bring Forward", "Send Backward", "Send to Back", "Rotate". Object formatting is shown not in a dialog but in the right pane, as with the form designer's properties (while selected; if closed with ×, it is not shown until opened again with right-click "Format Shape" etc.), and changed items are written immediately. As with Excel's Format Shape, the pane is divided into icon tabs, with a Code tab last. The order of tabs and the names of items match the Format Cells pane (Number, Text, Fill & Border, Properties), in this order: Text, Fill & Line, Effects, Size & Properties, Code: Text (the control's text (confirm with Ctrl+Enter), font (name, style, size, underline, color), text effects (strikethrough), text alignment (horizontal, vertical), text control (wrap text in shape; `WordWrap` of ActiveX controls), margins (left, right, top, bottom; buttons also have automatic)), Fill & Line (color, line width), Effects (shadow, reflection, glow), Size & Properties (Size (height, width (cm), rotation (°), flip horizontal, flip vertical, `AutoSize` of ActiveX controls), Properties (object positioning, print), Protection (lock, lock text), Alt Text, Control (below)), Code (the object's name and how to refer to it from code (`Sheet1.shapes("Oval 1")`; for ActiveX controls `Sheet1.CommandButton1`), events (the registered function, with buttons to view and register code), object model (the names of the `Shape` object model, with the current values of `Left`, `Fill.ForeColor.RGB`, `Placement`, `ControlFormat`, etc., shown in a list opened with triangles like browser developer tools. Read-only)). Esc returns to cell selection. Form controls too can be moved and resized with drag, handles, and arrow keys, and deleted with Delete or right-click "Delete" (`shape` of `object`; formatting, rotation, and z-order are not changed). In the right pane opened by right-click "Format Control" ("Properties" for ActiveX controls), depending on the kind, you change the text (`Caption`, `Value`), checked / unchecked, input range, linked cell, selected item, current value, minimum, maximum, incremental change, and page change, and text is changed over the control with F2, Enter, right-click "Edit Text", or double-click (when events cannot be opened), as with shapes (the text of buttons, labels, check boxes, option buttons, and group boxes; the `Caption` of ActiveX controls; the `Value` of text boxes and combo boxes. A caption takes a line break with Enter, a value is confirmed with Enter. Esc, Ctrl+Enter, or a click elsewhere confirms. A list box's value is changed in the pane). ActiveX controls are likewise moved, resized, and deleted. Embedded objects are not moved (they can be selected). The grid reads the anchor of an object rotated 45°–135° or 225°–315° as a rotated box, as Excel does. In Edit Points of a freeform ("Edit Points" on the right-click menu), dragging a vertex moves it, Ctrl+click on the line ("Add Point" on its right-click menu) adds one, and Ctrl+click on a vertex or Delete deletes it (`paths` of `object`). Shift+click selects several vertices, to move or delete together or to use the Align commands of Shape Format (Align Left, Align Center, Align Right, Align Top, Align Middle, Align Bottom, Distribute Horizontally, Distribute Vertically) on. The right-click menu of a vertex switches its kind: Anchor Point (no direction lines), Smooth Point (direction lines on one line; moving one turns the other) or Corner Point (direction lines moved separately), the current kind checked. Undo and Redo (Ctrl+Z / Ctrl+Y) while editing points stay in Edit Points and undo or redo one change (adding, deleting, moving a vertex and so on) at a time. A picture is cropped with Crop of Shape Format or of the right-click menu: the hidden parts are shown faintly, dragging the black handles changes the area shown, and dragging the picture changes what shows in it (`crop` of `object`; each drag is written at once and can be undone; Esc, Enter or a click elsewhere ends it). Remove Crop, in its ▾, shows the whole picture again.
  * Column width and row height: Drag the right edge of a column heading or the bottom edge of a row number (this changes the selected columns and rows together). Double-clicking the edge fits to the drawn cell contents. The right-click menu of headings has "Column Width…", "Row Height…", "Hide", and "Unhide".
  * Filter: The button at the lower right of a heading cell (the same ▼ square as Excel) opens a menu in the same layout as Excel (Sort A to Z, Z to A, "Clear Filter From "heading"", a search box, a checklist of values to show; dates as a tree of year, month, and day, including "(Blanks)"). Columns with many dates show a "Date Filters" submenu, columns with many numbers "Number Filters" (including Top 10…), and the others "Text Filters", which open Excel's "Custom AutoFilter" (up to two conditions with AND / OR: equals, is greater than, is greater than or equal to, begins with, contains, etc.) and "Top 10 AutoFilter". The button of a filtered column becomes a funnel icon.
  * Fill handle: Dragging the ■ at the lower right of the selection does `autofill`, and double-clicking copies down to the bottom of the data in the adjacent column.
  * Sheet tabs: Right-click gives "Insert…", "Delete", "Rename", "Move or Copy" (Create a copy), "Tab Color…". Double-clicking a tab edits the name in place (Enter or a click elsewhere confirms, Esc cancels). The + at the right end of the tabs and "Insert…" ask for the sheet name, code name (automatic if blank), and tab color in one dialog and insert after the displayed sheet. For the project's workbook, this is done with the editor's commands (§14.16) together with the files in `objects/` (including the confirmation for deleting a sheet); for other workbooks and the playground, with the `sheet` and `tabColor` edits (in the playground, the deleted sheet's `objects/<code name>.ras` is deleted too).
  * Undo and redo (Ctrl+Z, Ctrl+Y / Ctrl+Shift+Z): The extension keeps the file's contents from before each edit (50 per workbook, up to 200 MB in total) and writes them back. If something else (Excel, `ras pack`, sync) changes the file, the history is discarded.
* **Limitations:** The following cannot be done yet: creating icon combinations for conditional formatting, editing data validation, filtering by color, icon, above average, etc., specifying border line styles and colors, custom-list series such as weekdays and month names, clicking cells on other sheets while entering a formula to insert a reference, adding and editing notes, splitting windows (as opposed to freezing), gradients, patterns, line types (dotted, etc.), effects, and text formatting of shape formatting, grouping, inserting charts, ActiveX controls, and SmartArt, changing the name, color, font, etc. of ActiveX controls, and selecting multiple objects. Formulas in a sorted range that the stand-in cannot calculate become values. For a workbook with cells that could not be loaded (some workbooks made by non-Excel software), an edit that overwrites those cells is an error. There is no editing of workbooks open in Excel (a path that operates Excel). Chart series and conditional formatting ranges that reference cut-and-pasted cells are not re-targeted (formulas and defined names are). Cutting and pasting a cell with a formula the stand-in cannot calculate turns it into a value. Because the workbook is re-read for every edit, a large workbook (100,000 cells or more) takes several seconds per edit.

**New workbooks (`ras book new`):** Makes a workbook for the input of tests and debugging anew from CSV and JSON files. The sheet names and code names follow the project's workbook (`workbook` of `ras.toml`; another with `--template`), and the contents of `--sheet <sheet>=<file>` (a sheet name or code name) are written from A1. Sheets the template does not have are added at the end; `--no-template` makes only the sheets of `--sheet`. A file that exists is not replaced without `--force`.

```sh
ras book new test/fixtures/sales.xlsx --sheet Sheet1=data/sales.csv --sheet Master=data/master.json
```

* **CSV:** RFC 4180 (fields in `"`, `""`, line breaks in a field). The separator is `,` (a tab when the first line has tabs and no `,`). The encoding is UTF-8 (with or without a BOM), else Shift_JIS. A field's value is read as Excel reads what is typed into a cell (numbers, dates, `TRUE` / `FALSE`, formulas starting with `=`, else text).
* **JSON:** An array of rows (`[["Code", "Qty"], ["A1", 3]]`) or an array of objects (their keys become the header row, in the order they first appear). Strings stay text (not read as numbers); `null` is an empty cell.

**Sample workbooks (`ras book samples`):** Makes the workbooks that tests take as input by editing a source workbook. The edits are those of `ras book edit` (the same result as entering the cells in Excel; formulas are calculated again), so Excel is not needed. Which workbooks are made and how is written in a recipe (JSON) kept in the repository, so they can be made again.

```sh
ras book samples test/fixtures/samples.json            # make every workbook of the recipe
ras book samples test/fixtures/samples.json --only wrong.xlsx
ras book samples test/fixtures/samples.json --check    # are the files as the recipe makes them (exit code 1 if not)
```

```json
{
  "source": "real-report.xlsx",
  "samples": [
    { "output": "wrong.xlsx", "edits": [
      { "sheet": "Ledger", "set": { "S14": "X", "AC52": "type\nbroken" } },
      { "sheet": "Ledger", "clear": ["A80:AG80"] },
      { "op": "name", "name": "Print_Area", "scope": "Ledger", "ref": "'Ledger'!$A$1:$AG$70" },
      { "op": "sheet", "action": "remove", "sheet": "Basics" }
    ] }
  ]
}
```

* Paths are relative to the folder of the recipe. An item of `edits` is an edit of `ras book edit --op` (one with `op`), or the short forms `{"sheet", "set": {cell: input}}` (input as with `--set`; a formula when it starts with `=`) and `{"sheet", "clear": [ranges]}`. An edit without `sheet` is of the first sheet of the source.
* A name `Print_Area` / `Print_Titles` defined for a sheet (`scope`) is, as in Excel, that sheet's print area / print titles (`_xlnm.Print_Area`), replaced when there is one. When a sheet is removed, the references to it become `#REF!` whole, as in Excel (`Basics!$E$17:$G$31` → `#REF!`), and the formulas are calculated again.
* `--check` compares the files with what the recipe makes, without making them again (the comparison of `diff`, §14.14), so CI can make sure the inputs of the tests were not changed by hand.

> **Implementation note (current version):** The parts and data that `ras book edit`'s `activeX` (inserting ActiveX controls from the sheet preview) writes (`xl/activeX`, `<controls>`, VML shapes) follow the form of files saved by Excel and are confirmed by this repository's reading (grid, changes by `object`, the compiler's list of controls) and tests. In Excel 2021, it was confirmed that a workbook with all 10 kinds placed and a workbook with them resized can be opened, and that clicking a control to activate it does not change its appearance (text size). The colors of check boxes, option buttons, and labels are the same window colors that Excel places on a sheet (`BackColor` `&H80000005`, `ForeColor` `&H80000008`) (not the colors of a user form's buttons). As differences from controls Excel places, the font is the default font above rather than the workbook's Normal font (e.g. Yu Gothic 11pt), and the size when the size is omitted also differs in part from the size Excel's COM (`OLEObjects.Add`) places (check boxes and option buttons are 144 × 30 px, etc.).

### 14.15 Machine-readable diagnostics, explaining errors, and warnings about APIs unavailable in the stand-in

* **`--message-format json`:** For any command, prints errors and warnings to standard output as JSON, one per line (the human-readable display is not printed).

  ```json
  {"type":"diagnostic","code":"W0304","severity":"warning","message":"In RAS, write `cells` instead of `Cells` (…)",
   "file":"src/main.ras","range":{"start":{"line":3,"column":8},"end":{"line":3,"column":13}},
   "fixes":[{"file":"src/main.ras","range":{"start":{"line":3,"column":8},"end":{"line":3,"column":13}},"newText":"cells"}],
   "explain":"ras explain W0304"}
  ```

  `severity` is `error` / `warning` / `info` / `hint`. Lines and columns are 1-based, and columns are in UTF-16 code units (counted the same way as in editors). `fixes` are the edits that `ras check --fix` makes, and are present only when there are any. `related` are the places related to the diagnostic (the first declaration of a name declared twice, `E0101`, and the like), each with `file`, `range` and `message`, present only when there are any. The human-readable display shows them as lines `= <message>: <file>:<line>:<column>`, the language server as `relatedInformation`. The results of user form checks (`forms/*.form.json`) are written in the same shape (`file` is the form's file, `range` the place of the property at fault, its start and end the same; without `range` when the place is not known).
* **`ras explain <code>`:** Shows the meaning of that code, typical causes, and how to fix it (with an example for some). If the code is omitted, it prints a list. Every code the compiler emits has an explanation. In the human-readable display, when there are errors, it points to `ras explain`.
* **`ras doc <name>`:** From the bundled type definitions and the project's declarations, shows the signature, the doc comment, the name in VBA and whether the Excel stand-in has it (the same judgement as `W0510`–`W0513` below) of a name (`Range.find`, `Excel.Worksheet`, `msgBox`, `xlUp`, `path.join`; case-insensitive). It is the same as the quick info of the language server. `--list` lists the members of a type, enum or module (one per line, marking those the stand-in cannot do), `--json` writes JSON (`name`, `kind`, `signature`, `vba`, `doc`, `standIn`). A name that does not exist fails, showing similar names. When the head of a name is both a type and a function (`range`), it is the type when a member follows (`Range.find` is `find` of `Excel.Range`), otherwise the one written in the same case.
* **`ras doc --stand-in`:** Writes the list of the members of the objects the stand-in models and whether it has each, as Markdown (`--json`: one JSON object per line, with `object`). The reference's "Excel stand-in support" is this output; an automated test checks they match.
* **Quick info:** The quick info of a member of an object the stand-in models shows whether the stand-in has it (available, missing, needs Excel, not saved in the workbook, not calculated), whatever the setting of `ras check --target stand-in`.
* **`ras check --target stand-in`** (or `stand-in = true` under `[lint]` in `ras.toml`): Warns, before running, about things that cannot be used in runs that do not use Excel (`ras run`, `ras test`, Excel-less debug runs). It is not shown by default, because such code is fine when run as VBA in Excel.

  | Code | Description | Run-time error |
  |---|---|---|
  | `W0510` | Members not in the objects the Excel stand-in models (`Application` / `Workbook` / `Worksheet` / `Range` / `Characters` / `Window` / `SortFields` / `ListRows` / `FileDialog`…; the list is "Excel stand-in support"), the types of objects the stand-in has none of (`Excel.Chart` / `Excel.ChartObject` / `Excel.ChartObjects`) where they are written, worksheet functions (`WorksheetFunction`) the stand-in cannot calculate, and VBA standard functions not in the runtime | 438 (445 for VBA standard functions) |
  | `W0511` | Operations that need Excel itself (`application.run` (except of a project function named by a string) and handwritten VBA in `types/*.d.ras`, `getOpenFilename` / `getSaveAsFilename` / `fileDialog`) | 445 |
  | `W0512` | COM objects that cannot be created (a ProgID written as a string literal in `createObject("...")`, a host class that is `new`ed; other than `Scripting.FileSystemObject`, `Scripting.Dictionary`, `VBScript.RegExp`, `ADODB.Stream`, `Excel.Application`), objects that cannot be got (a class written as a string literal in `getObject`; other than Excel's, and with the path `""` other than those that can be created) | 429 |
  | `W0513` | Format settings the stand-in does not save in the workbook (those of `Font` / `Interior` / `Borders` / `Border` / `PageSetup` / `Tab` other than the saved ones; they can be set, but only give back what was set while the program runs, not what the workbook has) | None |
  | `W0514` | Argument values the stand-in does not support (`customOrder` (a custom list) of `sortFields.add` / `add2`, and `xlSortTextAsNumbers` for its `dataOption`). Only arguments written as numbers or enum members are checked | 1004 |

  The list of members the stand-in has (`crates/ras-compiler/stdlib/standin.json`) is generated from the stand-in's implementation by `tools/standin/members.js`, and automated tests verify that it matches the implementation. The list of settings `Font` / `Interior` / `Border` / `PageSetup` / `Tab` save in the workbook is generated the same way. Only references to members whose type is known are checked (members of `any` / `object`, those of what a member typed `object` in the type definitions returns included (`Worksheet.queryTables` and the like, which return objects the stand-in has none of; `selection`, `FormatConditions.item` and the like, whose kind depends on the value; `Worksheet.chartObjects(...)` and the like, which give one object or the collection by whether an argument is given; §2.6.5), and members of union-typed values are not checked). An object the stand-in has none of (`Excel.Chart`…) is warned about once where its type is written (the type of a variable or a parameter, `as`), not at its members (a member that returns one, such as `ws.chartObjects()`, is warned about itself). Of argument values, only those of `W0514` above are checked (what depends on the contents of the workbook, such as copying to another workbook a sheet whose formulas refer to a table of another sheet, is known only when it runs, and is not).

### 14.16 Adding, duplicating, deleting, and renaming sheets (`ras sheet`)

Lets you add, duplicate, delete, and rename sheets from VS Code and the CLI without operating Excel. A sheet and its file (`objects/<code name>.ras`; §12.2) correspond one to one, so the commands change **the workbook's sheet and the file in `objects/` together**.

```sh
ras sheet list                                   # list of sheets (tab name, code name, file, visibility)
ras sheet add Totals                             # adds sheet "Totals" at the end and creates objects/Sheet3.ras
ras sheet add Totals --code-name Summary --after Sheet1
ras sheet copy Sheet1 April                      # duplicates Sheet1 as "April" and duplicates objects/Sheet1.ras too
ras sheet remove Sheet3                          # deletes the sheet and the file
ras sheet rename Sheet1 --name Revenue --code-name Sales
```

* **Specifying a sheet:** By code name or tab name (if both match, the sheet with that code name; the same as `--sheet` in §14.14). Only worksheets are handled; chart sheets and `ThisWorkbook` are not.
* **Where it writes:** As with sync and `ras pack`, if the workbook is open in Excel it operates Excel (Windows only), and if closed it rewrites the workbook file directly (§14.9; atomic writing, backup, and verification after writing are the same as §14.9.3).
  * Changes made to a workbook open in Excel do not reach the file until it is saved in Excel (the command does not save). Meanwhile, the code name check is done on the open workbook (§12.2).
  * It is not done while a macro is running, in break mode, or while a cell is being edited (§14.6). It is an error and nothing is changed.
* **All or nothing:** The workbook is changed first, then the files in `objects/`. If it fails midway, the workbook is restored (for a workbook open in Excel, the added sheet is deleted or the name restored; deletion is done last, and if it fails nothing is changed).
* **Operations:**

  | Command | Workbook | `objects/` and source |
  |---|---|---|
  | `add <tab name>` | Adds an empty worksheet. Position by `--before <sheet>` / `--after <sheet>` (default is the end). Code name by `--code-name` (default, as in Excel, is the first free `Sheet<number>`) | Creates `<code name>.ras` (a comment-only file, the same as in §14.7.2) |
  | `copy <sheet> [<tab name>]` | Duplicates the sheet. Position by `--before` / `--after` (default is right after the source). The default tab name is `<original name> (2)`, as in Excel, and the code name is `--code-name` (default is the same as `add`) | Copies the source file as `<new code name>.ras` without changing its contents (the same as the duplication in §14.7.2) |
  | `remove <sheet>` | Deletes the sheet | Deletes `<code name>.ras` |
  | `rename <sheet>` | Changes the tab name with `--name` and/or the code name with `--code-name` (either or both) | When the code name is changed, renames the file and rewrites references to that code name across the whole project (`src/`, `objects/`, `forms/`, `test/`) (the same as the editor's rename; §16.2.5) |

* **Name checks:** The tab name follows Excel's rules (up to 31 characters, does not contain `: \ / ? * [ ]`, does not start or end with `'`, does not collide case-insensitively with other sheets). The code name is a VBA identifier that does not collide with the names of other sheets, modules, and forms (§12.1.1). A violation is an error and nothing is changed.
* **Confirmation for `remove`:** In the following cases, it shows the reason and does not delete. With `--force`, it deletes.
  * The file has code (a comment-only file does not count).
  * The project's source has a reference to that code name (deleting would cause a compile error; the reference locations are shown).
  * A formula or defined name in the workbook has a reference to that sheet (deleting would produce `#REF!`; the referencing cells and names are shown).
  * If there is no other visible sheet, Excel refuses the deletion, so even with `--force` it is an error.
* **`rename --name`:** References to the sheet from the workbook's formulas, defined names, charts, etc. are re-targeted by Excel if the workbook is open in Excel. When rewriting the file directly, ras re-targets formulas and defined names. Places in the source that refer to a sheet by the tab name as a string (`worksheets("Revenue")`) are not rewritten, and their locations are shown as warnings (there is no effect if the sheet is referenced by code name; §13.4).
* **Limitations when rewriting the file directly:**
  * `add`: Adds the sheet part, `xl/workbook.xml`, relationships, and `[Content_Types].xml`, and for a workbook with a VBA project, the document module (`VBA/dir`, `PROJECT`, `PROJECTwm`; §14.9.2).
  * `copy`: Duplicates cell values, formulas, formatting, merged cells, column widths and row heights, conditional formatting, data validation, and the sheet's view settings. Sheets with tables, PivotTables, charts, shapes, pictures, controls, or comments cannot be duplicated by rewriting the file (it is an error, directing you to open the workbook in Excel and do it there).
  * `remove`: Deletes the sheet part and the parts only that sheet uses (shapes, comments, etc.). Formulas and defined names that pointed to that sheet become `#REF!`, as in Excel. The calculation chain (`calcChain.xml`) is deleted and Excel is left to rebuild it.
  * `rename --name`: Re-targets formulas (cells, conditional formatting, data validation), defined names, chart references, hyperlink destinations, and the PivotTable's source sheet.
  * For a workbook that has sheets with no recorded code name (such as workbooks made by software other than Excel; code names are decided from the order as `Sheet<number>`), the code names of all sheets are written to the file first, so that code names do not shift when sheets are added or removed.
  * Binary-format workbooks (`.xlsb`) cannot be handled by rewriting the file (it is an error, directing you to open the workbook in Excel and do it there).
* **VS Code:** The extension exposes the same operations as commands (delegated to the language server's `workspace/executeCommand`; §7.4).
  * "RAS: Add Sheet", "RAS: Duplicate Sheet", "RAS: Delete Sheet", "RAS: Rename Sheet". They can be run from the right-click menu of `objects/` and the files in it in the Explorer, the title bar of the sheet file's editor, and the right-click menu of the tabs in the sheet preview (§14.14).
  * The tab name, code name, and position are asked for in input boxes. For deletion, a confirmation dialog shows the reasons `remove` refuses (there is code, there are references), and if accepted, it behaves like `--force`.
  * When a file in `objects/` is renamed in the Explorer, it asks whether to rename the sheet's code name as well, and if accepted behaves like `rename --code-name`. When a file is deleted, it asks whether to delete the sheet too (if not, the next sync recreates the file; §14.7.2).
  * After add and duplicate, the created file is opened. If the workbook file was rewritten, the open sheet preview is refreshed.
  * The extension calls the language server command `ras.sheet`. The argument is `{ action: "add" | "copy" | "remove" | "rename" | "list", sheet, name, codeName, before, after, force }`, and the result has the same form as `--json` (when refused, `{ ok: false, refused: [reasons] }`; when it could not be done, `{ ok: false, message }`).
* **Operations done in Excel:** When a sheet is added or duplicated in Excel, the next sync creates the file (§14.7.2). When a sheet is deleted or its code name changed in Excel, the file with no matching sheet gets `E0610`, and the message points to deleting or renaming the file (in VS Code this can be done with a quick fix).
* **`--json`:** Prints the result (the operation performed, the files created, deleted, or renamed, the number of rewritten references, warnings) as a single object.
* **Exit code:** 0 on success; 1 when `remove` refused to delete and gave reasons (it can be deleted with `--force`); 2 when it could not be done otherwise (a name check violation, no such sheet, Excel does not accept the operation, a write failure, a compile error, etc.). The same with `--json`.

### 14.17 Running, compiling and comparing in Excel (`ras excel`)

Writes the project into a copy of the workbook and, in an Excel started for this alone, runs a function or compiles the VBA (Windows only). It checks from the CLI alone what the stand-in (§14.10.8) cannot: how the code behaves in the real Excel, and whether a workbook with hand-written VBA compiles. Nothing is left stopped at a VBE dialog for a person to close.

```sh
ras excel compile                                   # compile the VBA and show where the errors are
ras excel run Report.rebuildReport                  # run a function (the module name can be left out)
ras excel run checkReport "C:\data\report.xlsx" 3 --json
ras excel run Hand.boom --book Hand.xlsm --timeout 60
```

* **Workbook:** `--book`, else `project.workbook` of `ras.toml`. The workbook itself is not written to. It is copied to `build/excel/run-<time>/`, the project is written into the copy offline (as `ras pack` does, §14.9; an `.xlsx` becomes an `.xlsm`), and that is opened. When it cannot be written (compile errors, drift, a hand-written module of the same name; `--overwrite` overwrites), nothing is run. The state before the run is kept in `before/`, the open workbooks after it in `after/`. The 5 newest folders are kept.
* **Excel:** A new instance is started (the Excel the user has open is not used). It is shown at its normal size off the screen unless `--visible` is given (then on the screen). It is not hidden because a hidden Excel behaves differently: `Worksheet.Activate` does not switch to its workbook, for one. It is not minimized because a minimized Excel fails `Validation.Add` with error 1004 (Excel 2021). The window off the screen does not take the focus, and Excel does not keep its place when it quits.
  * While it starts, the VBE's error trapping (`BreakOnServerErrors` of `HKCU\Software\Microsoft\VBA\7.1\Common` in the registry) is set to "Break on Unhandled Errors" and set back as soon as the VBE has read it (the VBE reads it once when it starts and does not write it back, so only that Excel has it). With the default "Break in Class Module", an error that leaves a class module unhandled (a class of the project, `Dialog`, an arrow function of a test) stops VBA there even when the caller handles it, and `Application.Run` fails with error 40040. As in JavaScript, errors reach the caller's `try` / `catch` and the handler of the macro entry. `AutomationSecurity` is set to low so the macros of the workbook (`Workbook_Open` included) run. Afterwards the workbooks are closed without saving and Excel is quit; if it does not end, its process is ended (`--keep-open` leaves Excel open with `--visible`).
* **Dialogs:** During each call the dialog watcher of §14.10.6 runs with the "locate" answer. Each dialog is read, answered as follows, and included in the result.
  * `MsgBox` and the like: the default answer (as `dismiss` of §14.10.6). With `--msgbox <vbYes etc.>`, the message boxes press the button of that result, in the order they are shown.
  * `InputBox` (VBA's `InputBox` and Excel's `Application.InputBox`): with `--inputbox <text>`, the text is typed into the box and OK pressed, in the order they are shown (Enter for `Application.InputBox`, whose buttons are not windows). Without it, the default answer (Cancel).
  * File dialogs (`GetOpenFilename`, `GetSaveAsFilename`, `Application.FileDialog`): with `--open-file <path>` (open dialogs) and `--save-file <path>` (save dialogs), the path is typed into the file name box and Open / Save pressed, in the order they are shown; `false` cancels. Without it, the default answer (Cancel).
  * A dialog is read and answered once its windows have stayed the same for 0.3 seconds (3 seconds at most): Windows builds the file dialogs bit by bit (the save dialog that follows an open dialog gets its file name box after its buttons).
  * The answers no dialog used are shown after the run.
  * A VBA run-time error: Debug is pressed, the module, line and code of the line are read from the VBE's selection (`ActiveCodePane.GetSelection`), and the VBA project is reset (the VBE's Reset). `Application.Run` returns an error (40040) as soon as Debug is pressed and leaves break mode behind, so the caller reads and resets too.
  * A compile error (the VBE's message): closed with OK; the location is read and the project reset likewise.
  * An error of RAS (one that reached a macro entry or an event handler; §12.4): before the call, `RAS_ErrorDialogs False` (§12.4.1) turns its dialog off, and after it `RAS_LastError` gives the error number, description, macro (or event) and `.ras` location, with no dialog to wait for. In a workbook without the RAS runtime (the baseline of `compare`), the error box of RAS (a `MsgBox` titled "RAS") is closed with OK and read as before.
  * Reading the location needs Excel's "Trust access to the VBA project object model". Without it, the result says the location could not be read and goes on.
* **Locations:** A VBA module and line are turned into a `.ras` file and line with `build/<module>.rasmap` (§14.8; the nearest mapped line above when the line has none). Hand-written VBA modules show the VBA location only.
* **`run`:** Calls `Application.Run "'<book>'!<module>.<function>"`. A function named like a VBA reserved word (`write` → `write_` and the like) is called by its VBA name, looked up in the generated modules. Integers and `true` / `false` are passed as such, other arguments as strings. The return value is shown as text (`Empty` is not shown). When the run has not ended after `--timeout <seconds>` (600 by default, 0 for no limit), Excel is ended. After the run, a copy of each open workbook is saved and compared with the file it was opened from (in the form of `diff`, §14.14). A new workbook that was never saved is named only.
* **`compile`:** Runs the VBE's "Compile VBAProject" (control 578, §14.6). The VBE shows a compile error after `Execute` has returned, so it waits until a dialog has come and gone (2 seconds when none comes).
* **`compare`:** To check a port, runs the same function with the same arguments in the workbook of the original macro (`--baseline`) and in a copy of the workbook with the project written into it, and compares the results.
  ```sh
  ras excel compare checkReport "C:\data\report.xlsx" --baseline original.xlsm
  ras excel compare Main.run --baseline original.xlsm --baseline-entry Module1.Run --ignore "Errors!G1" --ignore History
  ```
  * Each runs in an Excel started for it alone, as `run` does (the dialogs are handled the same way). The macro run in the original workbook is `--baseline-entry` (the name of the function when omitted).
  * The answers are given as for `run`: `--msgbox` / `--inputbox` / `--open-file` / `--save-file` are used by both runs, each from the first in the order the dialogs are shown; `--dialog` by the port only (it has the `dialog` module).
  * Both run with the workbook in `build/excel/run-<time>/book/` and the arguments that are files copied into `files/` (each run copies them afresh from the originals), so what a macro writes of `ThisWorkbook.Path` or of the paths of its inputs is the same on both sides.
  * What is compared: the outcome of the call (return value, error number, time-out; a run-time error of the baseline by the number of its dialog, an error of RAS in the port by the number `RAS_LastError` gives); the dialogs shown (kind, text and answer, in order; the dialogs of errors are left out, as their numbers are compared; not where VBA stopped); the workbooks open after the run (the workbooks run against each other, the others matched by name; the differences "baseline → port" are shown in the form of `diff`, §14.14). Cells that `--ignore <sheet>` / `--ignore <sheet>!<range>` covers are not compared (dates and the like that change every time).
  * `--json` prints `entry`, `args`, `baseline` / `port` (`workbook`, `macro`, `seconds`, `timedOut`, `returned`, `error`, `failed`, `openError`, `dialogs`), `workbooks` (`name`, `role`: `main` / `other`, `same`, `diff`, `note`) and `same`.
  * The exit code is 0 when they are the same, 1 when they differ, and 2 when they cannot be compared (a workbook cannot be opened, the project cannot be written, and the like).
* **`--json`:** Prints `workbook` (the copy opened), `ok`, `dialogs` (`kind`: `message` / `input` / `file` / `runtimeError` / `compileError` / `rasError` / `other`, `title`, `texts`, `answer`, `reset`, `error` (`number`, `description`), `location` (`module`, `line`, `code`, `ras` (`file`, `line`))), `entry`, `args`, `seconds`, `returned`, `error`, `timedOut`, `workbooks` (`name`, `path`, `changed`, `saved`, `diff`) and `compiled` as one object.
* **Exit code:** 0 when it ended normally; 1 when it stopped at a run-time or compile error or was ended at the time limit; 2 when it could not run (the project could not be written, Excel could not be started, and the like).

## 15. Project layout

### 15.1 Directories

```
myproject/
  ras.toml
  src/            *.ras (standard modules; one per file. §12.1.1)
  objects/        modules for sheets and ThisWorkbook (<code name>.ras, ThisWorkbook.ras). Corresponds to "Microsoft Excel Objects" in the VBE (§12.2)
  vba/            unmanaged VBA modules and user forms (two-way sync)
  forms/          user form designs (*.form.json) and code-behind (*.ras) (§14.11)
  types/          additional type definitions (*.d.ras)
  ribbon.xml      the ribbon of the workbook (Custom UI XML; §12.5)
  test/           tests (*.test.ras) and test helpers and fixtures. Not included in the build (§14.12)
  build/          generated output (.bas / .cls / .rasmap)
  build/sync/     the code last written by sync / ras pack (used to import code added in the VBE. §14.7.3)
  build/debug/    JavaScript and source maps for debug runs (§14.10)
  build/test/     JavaScript for test runs, and the workbooks of failed tests (§14.12)
```

### 15.2 `ras.toml`

```toml
[project]
name = "SalesReport"
workbook = "C:/work/SalesReport.xlsm"

[target]
host = "excel"          # currently only "excel"
vba6 = true             # also emit Declare statements for VBA6 (32-bit Office 2007 and earlier)
codepage = 932

[build]
opt-level = 1           # 0: no inlining / 1: automatic inlining in loops / 2: aggressive
inline-threshold = 40
erl = true              # add line numbers

[pack]
backup-generations = 5
# sign = "cert:CurrentUser/My/<thumbprint>"   # certificate used to re-sign
web = false             # true: embed the sources for RAS on web (as --web; §14.9.7)

[doevents]
enabled = true
interval-ms = 100       # minimum interval between DoEvents calls
loop-threshold = 10000  # minimum iteration count for a constant-count loop to get an insertion

[sync]
enabled = true
compileCheck = true
shared-memory-mb = 64
pull-unmanaged = true   # on sync / ras pack, convert hand-written VBA in the workbook to RAS and import it (§14.7.1); with false, ras pack writes the standard and class modules of vba/ back into the workbook (§14.7.5)
sheet-files = true      # on sync, create objects/<code name>.ras and objects/ThisWorkbook.ras for sheets and ThisWorkbook that have no file (§14.7.2)

[test]                  # §14.12.9
include = ["test/**/*.test.ras"]
timeout-ms = 10000

[[shared]]              # §15.2.1
path = "../common"
```

#### 15.2.1 Shared modules (`[[shared]]`)

When several projects use the same modules, put those modules in one folder and bring it into each project with `[[shared]]` in its `ras.toml`. The projects no longer copy files to one another, and a fix is made in one place.

```toml
[[shared]]
path = "../common"          # the folder of the shared modules (relative to the folder of ras.toml, or absolute)

[[shared]]
path = "../form2e"
into = "src/form2e"         # where its files are in the project; "src" when omitted
```

* **Treated as files of `src/`:** The `.ras` files of the folder (including those in subfolders) are treated the same as files of `src/` placed at `into`. In the example above, `../form2e/layout.ras` is `src/form2e/layout.ras`: it is imported with `import { header } from "src/form2e/layout"` and can be called by its module name `Layout` (§12.1.2). `ras build`, `ras pack`, sync, `ras run`, `ras test` (including `--excel`), debug runs and the editor make no difference between them and the project's own files. `.d.ras` files are type definitions (§15.3).
* **`import` in shared files:** The `import` paths in a shared file are also written as paths in the project that brings it in (from `../common/lib/num.ras`, `../common/str.ras` is `"src/str"`). So bring the same folder into every project with the same `into`.
* **`into`:** `"src"`, or a folder in `src/` (`"src/form2e"`). Anything else is an error. Files of sheets, `ThisWorkbook` and forms (`objects/`, `forms/`) and tests cannot be shared. Put tests in each project's `test/` (`[test] include` is matched against the place at `into`).
* **Name collisions:** When the module name of a shared file is the same, ignoring case, as that of a file of the project, another shared file, a sheet or a form, it is an error, as between files of the project (§12.1.1).
* **Positions:** Diagnostics, run-time errors (including `RAS_LastError`), test results and source maps show a shared file where it actually is (relative to the project folder: `../form2e/layout.ras:2:12`), or by its absolute path when it is on another drive.
* **Code changed in the VBE:** Code added in the VBE to the module of a shared file is taken over (§14.7.3) into the file in the shared folder, and so reaches the other projects that bring that file in.
* **Watching:** `ras build --watch` and `ras test --watch` also watch the shared folders. A shared file changed outside the editor is read again the next time the language server checks the project (when a file is edited or saved).
* A folder that does not exist is an error in `ras.toml`.

### 15.3 Host type definitions

* Type definitions for the Excel object model (`Excel.Range`, `Excel.Worksheet`, etc.) and for the Office and VBA standard functions are bundled.
* Other COM libraries (ADODB, etc.) are generated from their type libraries with `ras typegen`. Code that uses the generated types is emitted with late binding (`Object` + `CreateObject`) by default, to avoid depending on references (`@earlyBinding` switches to early binding; not implemented).
  * **`ras typegen <file> [-o <output>] [--stdout]`:** Reads a type library file (a `.tlb` in the MSFT format, or a PE file — `.dll` / `.olb` / `.ocx` / `.exe` — that has one as its `TYPELIB` resource). It uses neither the registry nor COM, so it works on every OS. The default output is `types/<library name>.d.ras` of the project. The old SLTG format is an error.
  * **Output:** A `declare namespace` named after the library with the enums (the values of their constants), the interfaces and dispinterfaces (except `restricted` types and members and `_NewEnum`) and the coclasses. Names are spelled as in the type library (the camelCase conversion of §15.3.1 is only for the bundled type definitions). Helpstrings become JSDoc, default values `@param name default value`. What the bundled type definitions or the project's other `types/*.d.ras` declare already is written as a `// (declared already)` comment instead: a type of the same name in the same namespace (`Stream` of `ADODB`, `Range` of `Excel`; for a library with bundled type definitions, only the types they lack are added), and an enum constant of the same name (constants are global names; also those of an earlier enum of the same library: Word's `emptyenum`, the `xl…` chart constants of PowerPoint and Word).
  * **Members:** A `propget` without arguments (with its `propput` / `propputref`) and a variable of a dispinterface become a property (`readonly` without a `propput`); a `propget` with arguments becomes a method with `@property` (for DISPID 0 also a call signature, as the default member); the others become methods. A method returning `HRESULT` returns its `[retval]` argument (`void` without one), and `lcid` arguments are left out. `[out]` pointer arguments become `byref`; `[optional]`, `[defaultvalue]` and `cParamsOpt` arguments optional; the last argument of a `vararg` method `...rest`.
  * **Types:** `VT_I2` → `short`; `VT_I4`, `VT_INT`, `VT_UI2`, `VT_UI4`, `VT_UINT`, `VT_ERROR` → `int`; `VT_UI1` → `byte`; `VT_R4` → `float`; `VT_R8` → `double`; `VT_CY` → `currency`; `VT_DATE` → `date`; `VT_BSTR` → `string`; `VT_BOOL` → `boolean`; `VT_VARIANT` → `any`; `VT_DISPATCH`, `VT_UNKNOWN` → `object`; `VT_DECIMAL` → `decimal`; `SAFEARRAY(T)` → `T[]`. The enums, interfaces and coclasses of the library are their names, an alias (`typedef`) its type. Structures, unions, the types of other libraries (`IDispatch` / `IUnknown` are `object`) and 64-bit integers are `any`.
  * **Coclasses:** An interface that `extends` the default interface, with the CLSID, the event interfaces and `@progId <library name>.<class name>` in its JSDoc.
* **`@progId`:** With `@progId Lib.Class` in the JSDoc of an interface of a type definition (`.d.ras`), `new Lib.Class()` becomes `CreateObject("Lib.Class")`, and `createObject("Lib.Class")` (a string literal) returns that type (like the bundled `Scripting.FileSystemObject` and the others).
* **Scripting Runtime and VBScript regular expressions:** Type definitions for `Scripting` (`FileSystemObject`, `File`, `Folder`, `Files`, `Folders`, `TextStream`, `Dictionary`) and `VBScript` (`RegExp`, `MatchCollection`, `Match`, `SubMatches`) are also bundled. Neither library is in the references, so **the generated VBA uses late binding** (variables are `Object`; no reference is needed).
  * **Creating:** Write `new Scripting.FileSystemObject()` / `new Scripting.Dictionary()` / `new VBScript.RegExp()`. A regular expression can also be created with a literal such as `/abc/i` (§2.8). They are emitted to VBA as `CreateObject("Scripting.FileSystemObject")` and so on. Other types (`File`, `TextStream`, etc.) cannot be created with `new`.
  * **Type of `createObject`:** A `createObject` call that passes one of these 3 ProgIDs as a string literal, such as `createObject("Scripting.FileSystemObject")`, has that type instead of `object` (case-insensitive). Member completion and type checking work. When the ProgID is passed in a variable, or for any other ProgID, the type is `object` as before.
  * **Enum values:** `forReading` / `forWriting` / `forAppending` (`IOMode`), `tristateTrue` / `tristateFalse` / `tristateUseDefault` (`Tristate`), and `windowsFolder` / `systemFolder` / `temporaryFolder` (`SpecialFolderConst`) are available. Without the reference, VBA has no such constants, so they are emitted to VBA as numbers (`fso.openTextFile(path, forReading)` becomes `fso.OpenTextFile(path, 1&)`). For attributes (`attributes`) and compare methods (`compareMode`), use the VBA constants (`vbReadOnly`, `vbTextCompare`, etc.).
  * **Collections:** `folder.files` / `folder.subFolders` / the result of `RegExp.execute` / a `Dictionary` (its keys) can be enumerated with `for...of` and the methods in §4.4.
  * **Dictionaries:** For a key-value dictionary, normally use `Map<K, V>` (§13.3). The `Scripting.Dictionary` type exists for existing code that uses `CreateObject("Scripting.Dictionary")` as is (values are `any`; set with `d[key] = value`, read with `d(key)` / `d.item(key)`).
  * **Importing hand-written VBA (§14.7.1):** `Dim fso As New FileSystemObject`, `As Dictionary`, `New RegExp`, `ForReading`, etc. are converted to these types and enum values.
  * See §14.10.5 for how debug runs handle them.
* **ADO Stream:** Type definitions for `ADODB` (`Stream` and the enums `StreamTypeEnum`, `SaveOptionsEnum`, `StreamReadEnum`, `StreamWriteEnum`, `LineSeparatorEnum`) are also bundled. It is used to read and write text with a specified character encoding (set `charset` to `"utf-8"`, `"shift_jis"`, etc.). As with `Scripting`, it uses late binding, and is created with `new ADODB.Stream()` / `createObject("ADODB.Stream")` (which has that type). Enum values (`adTypeBinary`, `adTypeText`, `adSaveCreateOverWrite`, `adReadLine`, etc.) are emitted as numbers. The RAS standard library's `fs.readText` / `fs.writeText` (§15.4.4) use it, so normally use those instead.

#### 15.3.1 Name spelling

The Excel / VBA / Office type libraries define member names in PascalCase (`Cells`, `ScreenUpdating`). In RAS source, they are referenced as follows, to match JavaScript naming conventions. Completion, quick info, and diagnostic messages also show this spelling.

| Target | Spelling in RAS | Examples |
|---|---|---|
| Properties and methods | camelCase | `ws.cells(r, 1).value`, `application.screenUpdating`, `range.interior.color` |
| Global objects and functions | camelCase | `application`, `thisWorkbook`, `activeSheet`, `worksheets`, `msgBox(...)`, `left(s, 1)`, `debug.print(...)`, `err.number` |
| Types (interfaces and enums) and namespaces | stay PascalCase | `Excel.Worksheet`, `XlCalculation`, `VBA.ErrObject` |
| Enum constants | as in the type library | `xlUp`, `vbCrLf`, `msoTrue` |

* **Conversion rule:** Lowercase the leading run of uppercase letters as one word. If another word follows, its first letter stays uppercase. `Value` → `value`, `VBProject` → `vbProject`, `RGB` → `rgb`, `UBound` → `uBound`, `CStr` → `cStr`, `FormulaR1C1` → `formulaR1C1`.
* **Globals that collide with keywords:** A global whose converted name would be a RAS keyword keeps its VBA spelling (`Switch(...)`). Members are written after a `.`, so they may collide with keywords (`range.delete()`, `ws.select()`).
* **Generated VBA:** Emitted with the type library's spelling (`ws.Cells(r, 1).Value`). Members of an untyped value (`any` / `object`) are also emitted with that spelling when the bundled type definitions have a member of the same name (`activeSheet.cells(1, 1)` → `ActiveSheet.Cells(1, 1)`).
* **When written in the VBA spelling:** VBA is case-insensitive, so writing `ws.Cells(r, 1).Value` resolves to the same member. However, it produces a warning (`W0304`). `ras check --fix` and the editor's quick fix rewrite it to camelCase.
* **Names declared by the project stay as they are:** Sheet code names (`Sheet1`) and names declared in `types/*.d.ras` are referenced as written and emitted as is. Only names in the bundled type definitions are converted.
* **Writing the bundled type definitions:** The `.d.ras` files themselves are written in the type library's spelling (the same form as the output of `ras typegen`). The element type of a collection is expressed with a type argument (`interface Sheets<T>`). A host type used without type arguments gets its default type argument if it has one (`Excel.Sheets` is `Excel.Sheets<Excel.Worksheet | Excel.Chart>`; §2.6.5), and otherwise its elements are `object`. Even for members that the type library declares as returning Object / Variant, when the value's type is known it is written as a union type (§2.6.5).

#### 15.3.2 File operations that use file numbers

VBA's `Open` / `Close` / `Print #` / `Write #` / `Input #` / `Line Input #` / `Get` / `Put` / `Seek` / `Lock` / `Unlock` / `Width #` / `Name` / `Reset` are statements with their own syntax and cannot be called as functions. In RAS, they are written as built-in functions. Names and argument order follow VB.NET's `Microsoft.VisualBasic.FileSystem`, which turned the same statements into functions (`FileOpen`, `PrintLine`, `LineInput`, etc.). The generated VBA contains the original statements.

```typescript
export function writeLines(path: string, lines: string[]) {
    const f = freeFile();
    fileOpen(f, path, forOutput);
    for (const line of lines) printLine(f, line);
    fileClose(f);
}

export function readLines(path: string): string[] {
    const lines: string[] = [];
    const f = freeFile();
    fileOpen(f, path, forInput, accessRead, lockShared);
    while (!eof(f)) lines.push(lineInput(f));
    fileClose(f);
    return lines;
}
```

**Output VBA code (excerpt):**
```vba
    f = FreeFile()
    Open path_ For Output As #f
    For ras_i = 0 To RAS_Len(lines) - 1&
        line = lines(ras_i)
        Print #f, line
    Next ras_i
    Close #f
    ...
    Open path_ For Input Access Read Shared As #f
    ...
    Do While Not EOF(f)
        Line Input #f, ras_t1
        ...
        lines(ras_len_lines) = ras_t1
        ...
    Loop
    ...
    Close #f
```

| RAS | VBA | Description |
|---|---|---|
| `fileOpen(n, path, mode, access?, share?, recordLength?)` | `Open path For mode [Access …] [Lock …] As #n [Len = …]` | Opens a file. `mode` is `forInput` / `forOutput` / `forAppend` / `forBinary` / `forRandom` (`FileIO.OpenMode`), `access` is `accessRead` / `accessWrite` / `accessReadWrite` (`FileIO.OpenAccess`), and `share` is `lockShared` / `lockRead` / `lockWrite` / `lockReadWrite` (`FileIO.OpenShare`). When not specified, use `accessDefault` / `lockDefault` (placeholders for writing the later arguments) |
| `fileClose(n1, n2, …)` / `fileClose()` | `Close #n1, #n2` / `Close` | Closes files. With no arguments, closes all of them |
| `reset()` | `Reset` | Closes all files |
| `printLine(n, a, b, …)` | `Print #n, a; b` | Writes the values one after another, then a line break (`printLine(n)` is an empty line) |
| `print(n, a, b, …)` | `Print #n, a; b;` | Writes the values one after another, with no line break |
| `writeLine(n, a, b, …)` | `Write #n, a, b` | Writes comma-separated values, then a line break (strings are enclosed in `"`; the format that `Input #` can read) |
| `write(n, a, b, …)` | `Write #n, a, b,` | Same, with no line break |
| `input(n, v1, v2, …)` | `Input #n, v1, v2` | Reads comma-separated values into variables |
| `lineInput(n)` | `Line Input #n, v` | Reads one line and returns it (`string`) |
| `inputString(n, count)` | `Input$(count, #n)` | Reads `count` characters and returns them |
| `fileGet(n, v, record?)` | `Get #n, record, v` | Reads from a `forBinary` / `forRandom` file into a variable |
| `filePut(n, value, record?)` | `Put #n, record, value` | Writes to a `forBinary` / `forRandom` file |
| `seek(n)` / `seek(n, position)` | `Seek(n)` / `Seek #n, position` | Returns / moves the position of the next read or write (bytes or records, 1-based) |
| `lock(n, from?, to?)` / `unlock(n, from?, to?)` | `Lock #n, from To to` / `Unlock …` | Prohibits / allows reads and writes by other processes |
| `fileWidth(n, width)` | `Width #n, width` | The line width (the number of columns at which `Print #` wraps; 0 means unlimited) |
| `rename(oldPath, newPath)` | `Name oldPath As newPath` | Renames (moves) a file or folder |

* **Functions that take a file number:** `freeFile()`, `eof(n)`, `lof(n)`, `loc(n)`, and `fileAttr(n, 1)` are used as the VBA standard functions (camelCase per §15.3.1). The value of `fileAttr(n, 1)` is the same as the values of `FileIO.OpenMode` (`fileAttr(n, 1) == forBinary`).
* **Functions that do not take a file number:** `dir`, `kill`, `fileCopy`, `fileLen`, `fileDateTime`, `getAttr` / `setAttr`, `mkDir`, `rmDir`, `chDir`, `chDrive`, and `curDir` are called as VBA standard functions (`kill(folder + "\\*.tmp")`, `dir(path, vbDirectory)`).
* **Constant arguments:** The mode, access, and lock of `fileOpen` become keywords of the VBA `Open` statement, so write the constants directly (a variable or expression is error `E0416`). The `FileIO` enums do not exist in VBA, so when used as values (in comparisons, etc.) they are emitted as numbers.
* **Values to write:** `print` / `printLine` convert each value to a string by the same rules as `${}` before writing (unlike VBA's `Print #`, no spaces are added around numbers; `true` is `true`). `write` / `writeLine` pass values through as they are, so the result has the VBA `Write #` format (strings as `"…"`, booleans as `#TRUE#`, dates as `#2024-01-31#`). Numbers, strings, booleans, and dates (including `any`) can be written; an object or array is an error (`E0381`).
* **Read targets:** The targets of `input` and `fileGet` are variables, fields, or array elements (the same rules as a `byref` argument; a literal or expression is `E0406`). VBA's `Input #` / `Get` can read only into variables, so when reading into a field or element, RAS reads into a temporary variable and then assigns. `fileGet` / `filePut` handle variables of number, string, boolean, and date types, and one-dimensional arrays of them (an array is read or written for as many elements as it has). When an expression is passed to `filePut`, it is put in a temporary variable of the expression's type before writing (so that the byte count is determined by the RAS type; `filePut(f, 1)` writes the 4 bytes of a `Long`).
* **Debug runs:** In debug runs, tests, and the playground, which have no Excel, the runtime (`ras-scripting.js`) keeps a table of file numbers and reads and writes in the same formats as VBA on Japanese Windows (text is ANSI (Shift_JIS) with CR LF, the `Write #` format, the byte sequences of `Get` / `Put`, and the string length of `forRandom` (2 bytes)). Errors also use the VBA numbers (52 bad file name or number, 53 file not found, 54 bad file mode, 55 file already open, 59 bad record length, 62 input past end of file, 63 bad record number, 67 too many files, 75 path/file access error). `lock` / `unlock` only check that the file is open and do not lock. `Variant` and objects with `Get` / `Put` are not supported (error 445).
* **Importing hand-written VBA (§14.7.1):** These statements are converted to the functions above (`Open p For Input As #1` → `fileOpen(1, p, forInput)`, `Line Input #1, s` → `s = lineInput(1)`, `Input(5, #1)` → `inputString(1, 5)`). The `,` of `Print #` (next tab position) and `Spc` / `Tab` are not converted (left as TODO).

#### 15.3.3 The `Like` operator and `Null` (`like` / `dbNull`)

VBA's `Like` operator and `Null` are keywords, neither functions nor variables. In RAS, they are written as the built-in function `like` and the constant `dbNull`.

```typescript
export function isCode(s: string): boolean {
    return like(s, "[A-Z]##-*");
}

export function clearMemo(rs: object) {
    rs.fields("memo").value = dbNull;
    if (isNull(rs.fields("note").value)) {
        rs.fields("note").value = "";
    }
}
```

```vba
Public Function isCode(ByVal s As String) As Boolean
    isCode = s Like "[A-Z]##-*"
End Function

Public Sub clearMemo(ByVal rs As Object)
    rs.fields("memo").Value = Null
    If IsNull(rs.fields("note").Value) Then
        rs.fields("note").Value = ""
    End If
End Sub
```

* **`like(text: string, pattern: string): boolean`:** Emits `text Like pattern`. The pattern is VBA's: `?` is any single character, `*` is zero or more characters, `#` is a single digit, `[abc]` / `[a-z]` is any one of the listed characters (range), and `[!abc]` is any one character other than those. `[*]`, `[?]`, `[#]`, and `[[]` are the characters themselves. The generated module has `Option Compare Binary`, so it distinguishes case and full-width from half-width (for a case-insensitive comparison, normalize first, as in `like(s.toUpperCase(), "A*")`). When the pattern is invalid (an unclosed `[`, or a reversed range), it is run-time error 93. If the project declares a function named `like`, that one takes precedence.
* **`dbNull` (`any`):** Emits VBA's `Null`. Use it to put `Null` into a database field or control value, or to return `Null`. Check whether a value is `Null` with `isNull(v)`.
  * RAS's `null` is not `Null`: put into an `any`, it becomes `Empty`, and for an object type it becomes `Nothing` (§13.2). `v == null` and `v ?? x` treat `Empty`, `Nothing`, and `Null` alike as no value (`RAS_IsNullish`).
  * `dbNull` is not an object, so an assignment to an `any` is emitted as `v = Null`, without the `Set` check (`RAS_Assign`). Putting `Null` into a variable of a number, string, or similar type causes run-time error 94 (Invalid use of Null), as in VBA. Converting to a string in a template string or with `+` gives an empty string (`RAS_Str`).
  * **Comparing with `==` / `!=`:** `==` / `!=` of `any` values becomes VBA's `=` / `<>`. When one side is `Null`, so is the result: as the very condition of an `if` / `while` / `for` / `?:`, `==` and `!=` are both false (the branch for false is taken); stored in a variable, used with `&&` / `||` or returned, it is run-time error 94. Comparing `dbNull` itself, or a variable the function assigns `dbNull` to (except one the same function checks with `isNull()`), with `==` / `!=` is a warning (`W0314`). Check with `isNull(v)`.
* **Debug runs (§14.10):** The runtime evaluates `like` by the same rules. `dbNull` is a dedicated value distinct from `Empty` (`null`): `isNull(dbNull)` is `true`, `isEmpty(dbNull)` is `false`, `typeName(dbNull)` is `"Null"`, and `varType(dbNull)` is `1` (`vbNull`). `==` / `!=` behave as in VBA: false as the very condition, run-time error 94 as a value (`$rt.eqCond` / `$rt.eqValue`). In a run connected to Excel, it is passed to COM as `Null` (`VT_NULL`); the Excel stand-in makes assigning it to a cell an empty cell (as Excel does). A `Null` received from COM is still read as `null` (`Empty`), as before.

### 15.4 Strings, arrays, paths, files, CSV, JSON, XML, and timing (RAS standard library)

#### 15.4.1 Strings

Extension methods (`ras_text`; usable without an import. §3.2.4) and the arguments of the built-in `split` / `trim`.

| Member | Description |
|---|---|
| `s.width(): int` | The width, counting half-width characters as 1 and full-width characters as 2 (the same as the Shift_JIS byte count; used for the columns of fixed-length text) |
| `s.leftWidth(n)` / `s.rightWidth(n)` | The part from the start / end that fits in width `n` (a full-width character is not included if only half of it would fit) |
| `s.midWidth(start, n = -1)` | The part that fits in width `n`, starting from position `start` counted by width (from 0); omit `n` to go to the end |
| `s.toValue(): any` | A value of the type that fits the content: `"TRUE"` / `"FALSE"` become a boolean, a number (including full-width digits and digit separators) becomes a `double`, a date becomes a `date`, and anything else stays the original string |
| `s.countMatchChars(other): int` | The number of shared characters (regardless of order; a character counts as many times as it occurs in both) |
| `s.longestCommonSubsequence(other): string` | The longest common subsequence |
| `s.split(re)` | Splits at the places that match a regular expression (`/\s*,\s*/`) (`RAS_SplitRegExp`; always all matches, regardless of `global`). Unlike JavaScript, what capture groups match is not included. An empty string gives an empty array (as VBA's `Split` does, like `split(",")`) |
| `s.trim(chars)` / `trimStart(chars)` / `trimEnd(chars)` | Removes the characters contained in `chars` from both ends / the start / the end (`RAS_TrimChars`; `"　 x 　".trim("　 ")`). With no argument, only half-width spaces, as with VBA's `Trim$` |

* **Width:** Half-width characters are ASCII characters (`U+0000` to `U+007E`) and half-width katakana and punctuation (`U+FF61` to `U+FF9F`). A surrogate pair counts as 2.
* **`toValue`:** Decided by applying `IsNumeric` / `IsDate` to `StrConv(s, vbNarrow)` (read with the regional settings of Japanese Windows). An empty string stays an empty string.

#### 15.4.2 Arrays

Extension methods (`ras_array`; usable without an import).

* **`xs.unique(): T[]`:** A new array with duplicates removed (in order of first appearance; compared with `==`, as `includes` does).
* **`m.flat(): T[]`:** Turns a 2-D array into a 1-D array, laid out row by row from the left (`range.toArray().flat()`).

#### 15.4.3 Paths (`path`)

Used with `import * as path from "path";` (`RAS_Path`). It handles path strings only and does not touch files. Both `\` and `/` are accepted as separators; when joining, `\` is used.

* **`path.join(...parts)`:** Joins with a single separator between parts (empty parts are skipped; `path.join("C:\\data", "2026", "sales.xlsx")`).
* **`path.basename(p, ext = "")` / `path.dirname(p)` / `path.extname(p)`:** The last part (with `ext` removed if it ends with it), the folder without it (`"."` if there is no separator; `C:\` for `C:\sales.xlsx`), and the extension (from the `.`; `.gitignore` gives `""`). A trailing separator is ignored.
* **`path.root(p)`:** The root (`"C:\\"`, `"\\\\server\\share\\"`, `"\\"`; `""` for a relative path).
* **`path.sep`:** `"\\"`.

#### 15.4.4 Files and folders (`fs`)

Used with `import * as fs from "fs";` (`RAS_Fs`; creates one `Scripting.FileSystemObject` and reuses it).

* **`fs.exists(p)` / `fs.isFile(p)` / `fs.isDirectory(p)`:** Whether it exists / is a file / is a folder.
* **`fs.list(dir, hidden = false): string[]`:** The paths of the folders and files directly under it (folders first).
* **`fs.walk(dir, pattern = "*", directories = false, files = true, hidden = false): string[]`:** The paths of the files (and of folders with `directories`) whose names match `pattern`, including subfolders. `pattern` is a wildcard (a `like` pattern; case-insensitive) or a regular expression.
* **Hidden items:** When `hidden` is `false` (the default), hidden and system files (attributes), names that start with `.`, and Office lock files (`~$`) are excluded, and the inside of hidden folders is not searched.
* If the folder does not exist, `list` / `walk` return an empty array.

**Reading and writing text files with a specified character encoding:** The `TextStream` of `Scripting.FileSystemObject` and the `Open` statement (§15.3.2) handle only ANSI (Shift_JIS on Japanese Windows) or UTF-16, so reading and writing is done with `ADODB.Stream` (§15.3).

```typescript
import * as fs from "fs";

export function convert(src: string, dest: string) {
    const text = fs.readText(src);                        // detect the encoding and read (BOM → UTF-8 → Shift_JIS)
    fs.writeText(dest, text, "shift_jis");                // write as Shift_JIS
    fs.writeText(dest + ".txt", text, "utf8bom");         // UTF-8 with BOM
    fs.writeText(dest + ".log", "appended\r\n", append: true); // append to the end (no BOM is written)
    for (const line of fs.readLines(src, "utf8")) {      // array of lines (line breaks are CR LF, LF, or CR)
        debug.print(line);
    }
    debug.print(fs.detectEncoding(src));                  // "utf8bom" / "utf8" / "cp932" / "utf16le" / "utf16be"
}
```

* **`fs.readText(p, encoding = "auto"): string`:** Reads the whole file. A leading BOM is removed, and line breaks stay as in the file. If the file does not exist, error 53.
* **`fs.writeText(p, text, encoding = "utf8", append = false)`:** Recreates the file and writes (with `append`, appends to the end; no BOM is written when appending). Line breaks stay as in `text`. Characters that cannot be represented become `?`.
* **`fs.readLines(p, encoding = "auto"): string[]` / `fs.writeLines(p, lines, encoding = "utf8", newline = "\r\n", append = false)`:** Read and write as an array of lines. `readLines` splits at CR LF, LF, or CR, and does not include the empty line after the last line break. `writeLines` adds `newline` after each line.
* **`fs.detectEncoding(p): string`:** `"utf8bom"` / `"utf16le"` / `"utf16be"` if there is a BOM; otherwise `"utf8"` if the bytes are valid UTF-8 (including ASCII-only and empty files); otherwise `"cp932"`.
* **`fs.encodingName(name): string`:** Normalizes an encoding name to the canonical name (see the table below). Other names are returned in lowercase.
* **Encoding names** (case-insensitive; `_` and `-` are not distinguished; the names are the same as xljs's `encoding`):

  | Name | Aliases | When reading | When writing |
  |---|---|---|---|
  | `"auto"` | `""` | Decided by the BOM and by whether the bytes are valid UTF-8; if neither applies, Shift_JIS | Same as `"utf8"` |
  | `"utf8"` | `"utf-8"` | A BOM may or may not be present | No BOM |
  | `"utf8bom"` | `"utf-8-bom"`, `"utf-8-sig"`, etc. | Same as `"utf8"` | With BOM |
  | `"cp932"` | `"shift_jis"`, `"sjis"`, `"windows-31j"`, `"ms932"`, etc. | Shift_JIS (CP932, including Windows extension characters) | Same |
  | `"eucjp"` | `"euc-jp"` | EUC-JP | Same |
  | `"iso2022jp"` | `"iso-2022-jp"`, `"jis"` | JIS (ISO-2022-JP) | Same |
  | `"utf16le"` | `"utf-16"`, `"unicode"` | UTF-16 LE (a BOM may or may not be present) | With BOM |
  | `"utf16be"` | `"utf-16be"`, `"unicodeFFFE"` | UTF-16 BE (same) | With BOM |

  Other names are passed as is to the `charset` of `ADODB.Stream` (`"big5"`, `"iso-8859-1"`, etc.; names found under `MIME\Database\Charset` in the Windows registry).
* **VBA:** Emitted to `RAS_ReadText` and others in `RAS_Fs`. The file is read into a binary `ADODB.Stream`, the BOM and whether the bytes are valid UTF-8 are checked using a `Byte` array, and then it is read with a text stream whose `charset` is set. When writing, what was written to a text stream is turned into binary, and it is saved without the BOM that ADO adds (`SaveToFile` overwrites; with `append`, the new text is added after the file's existing content and then saved).

#### 15.4.5 CSV (`csv`)

Used with `import * as csv from "csv";` (`RAS_Csv`). Tables are passed as 2-D arrays (rows × columns; the same form as `range.toArray()` / `range.fromArray()`. §9.2.1).

```typescript
import * as csv from "csv";

export function importSales(src: string) {
    const rows = csv.read(src, cast: true);                    // detects the encoding; converts to numbers, dates, TRUE/FALSE
    Sheet1.range("A1").fromArray(rows);
    const data = Sheet1.range("A1").currentRegion.toArray();
    csv.write(src + ".out.csv", data);                         // UTF-8 with BOM (no garbled text when opened in Excel)
    csv.write(src + ".sjis.csv", data, "shift_jis");
    const tsv = csv.stringify(data, delimiter: "\t");          // tab-separated string
    const back = csv.parse(tsv, delimiter: "\t");              // any[][]
    debug.print(back.rows, back.cols);
}
```

* **`csv.parse(text, delimiter = ",", cast = false, trim = false, skipEmptyLines = true, comment = ""): any[][]`:** Turns a CSV string into a 2-D array. A value enclosed in quotes (`"`) can contain the delimiter, line breaks, and `""` (a single quote). Characters between a closing quote and the next delimiter are appended to the value as they are. Line breaks may be CR LF, LF, or CR. In rows with fewer columns than the others, the missing columns are filled with `""` (`null` with `cast`). `trim` removes whitespace around values, `skipEmptyLines` skips empty lines, and `comment` (such as `"#"`) skips lines that start with that string. A leading BOM (`U+FEFF`) is removed. The delimiter is a single character other than a quote or a line break.
* **`cast` (`csv.castValue(s)`):** An empty value becomes `null`; `TRUE` / `FALSE` (case-insensitive) become a boolean; a number (including thousands separators such as `1,234`, and exponents) becomes an `int` (no decimal point or exponent, up to 9 digits) or a `double`; a date (`2026/4/1`, `2026-04-01`, `2026/4/1 9:30`, `2026/04/01 09:30:15`) becomes a `date`; anything else stays a string. Digit strings with a leading 0 (`007`; codes) and digit strings of 16 or more digits stay strings so that their digits do not change. Quoted values are converted too (as when opened in Excel).
* **`csv.stringify(rows: T[][], delimiter = ",", newline = "\r\n", quoteAll = false): string`:** Turns a 2-D array into CSV. `newline` is added after each row (an empty array gives `""`). Values are written with `csv.formatValue(v, delimiter, quoteAll)`: `null` is empty, booleans are `TRUE` / `FALSE`, dates are `2026/04/01` (`2026/04/01 09:30:00` if there is a time), cell error values are `#N/A` and so on, and anything else is the same as `${v}`. Values that contain the delimiter, a quote, or a line break (all values with `quoteAll`) are enclosed in quotes, and quotes inside become `""`.
* **`csv.read(p, encoding = "auto", …)` / `csv.write(p, rows, encoding = "utf8bom", …, append = false)`:** Reads a file and `parse`s it / `stringify`s and writes it. Encoding names are those in §15.4.4. The default for writing is UTF-8 with BOM (no garbled text when Excel opens the file by double-click); for the same Shift_JIS as Excel's "CSV (Comma delimited)", use `"shift_jis"`.

#### 15.4.6 JSON (`json`)

Used with `import * as json from "json";` (`RAS_Json`).

```typescript
import * as json from "json";

export function loadSettings(p: string): string {
    const v = json.read(p);                                    // detects the encoding
    if (!json.isMap(v)) return "";
    const settings = v as Map<string, any>;                    // an object is a Map<string, any>
    const items = settings.get("items") as any[];              // an array is an any[] (0-based)
    debug.print(items.length, json.get(v, "items[0].name"), json.get(v, "owner.mail") ?? "(none)");
    settings.set("updated", now());
    json.write(p, settings);                                   // indent 2, UTF-8 without BOM
    return json.stringify(settings);                           // single-line JSON
}
```

* **`json.parse(text): any`:** Values map as follows: an object → `Map<string, any>` (`Scripting.Dictionary`; keeps key order; if the same key appears twice, the later one wins), an array → `any[]` (0-based), a number → `int` (no decimal point or exponent, up to 9 digits) or `double`, a string (including escapes such as `\uXXXX`) and a boolean stay as they are, and `null` → `null` (`Empty`). A syntax error is an error with the line, column, and the character at that position (the same number as `throw new Error(…)`). A leading BOM is skipped.
* **Getting values out:** A value is `any`, so give it a type with `as Map<string, any>` / `as any[]` before use (`instanceof` cannot narrow to `Map`, so check for an object with `json.isMap(v)` and for an array with `isArray(v)`). `json.get(v, path)` returns the value at the position where keys are joined with `.` and array elements are written as `[0]` or `.0` (`null` if anything on the way is missing; `json.get(v, "items[1].price") ?? 0`). A 2-D array (such as `range.toArray()`) is addressed with two indexes, row and column (`json.get(table, "[1][2]")`). An out-of-range index (including one that does not fit in an `int`) and arrays of 3 or more dimensions give `null`.
* **`json.stringify(value, indent = 0): string`:** A `Map<K, V>` and a `Scripting.Dictionary` become an object (keys are converted to strings); arrays (1-D, arrays of arrays, and `Collection`) become an array; a 2-D array (`T[][]`, `range.toArray()`, the `range.value` of multiple cells, a 2-D `redim`) becomes an array of arrays of rows; strings, numbers, and booleans stay as they are; a date becomes `"2026-04-01"` (`"2026-04-01T09:30:00"` if there is a time; in local time, with no time zone offset); and `null`, `dbNull`, `Nothing`, and cell error values become `null`. Specifying a number of spaces in `indent` adds line breaks and indentation. Other objects, such as structs and class instances, are an error (naming the type). Strings escape `"`, `\`, control characters, and `U+2028`/`U+2029`, and Japanese and similar text is written as is.
* **`json.read(p, encoding = "auto"): any` / `json.write(p, value, indent = 2, encoding = "utf8")`:** Reads a file and `parse`s it / `stringify`s and writes it (with a line break at the end).
* **VBA:** Reading is recursive descent, and strings are extracted by jumping to the delimiter with `InStr`. Writing collects partial strings into an array (doubling it when it runs out) and `Join`s them at the end (so long JSON does not get slow from repeated `&`).

#### 15.4.7 XML (`xml`)

Used with `import * as xml from "xml";` (`RAS_Xml`). It does not use MSXML; RAS parses and writes the XML itself (so debug runs and tests give the same results). A document is represented as a tree of `xml.XmlNode`.

```typescript
import * as xml from "xml";

export function readOrders(p: string) {
    const root = xml.read(p);                                    // the root element; the encoding is decided by the BOM and the XML declaration
    for (const order of root.elements("order")) {               // child elements
        debug.print(order.attr("id"), order.childText("customer/name"), order.element("total").text);
    }
    debug.print(root.descendants("item").length);               // descendant elements

    const doc = xml.element("orders");                           // a new document
    const o = doc.addElement("order").setAttr("id", "A-1");
    o.addElement("name", "apples & oranges");                    // & and the like become &amp; when written
    o.addComment("memo");
    xml.write(p + ".out.xml", doc);                              // <?xml version="1.0" encoding="UTF-8"?> and indent 2
    debug.print(xml.stringify(doc, 0));                          // single line
}
```

* **`XmlNode`:** `type` (`"element"`, `"text"`, `"cdata"`, `"comment"`); for an element, `name` (`ns:item` if there is a prefix), `attributes` (`Map<string, string>`; in the order written), `children` (a copy of the array of child nodes), and `childCount`; for text, CDATA, and comments, `value`; and `isElement`.
  * **Attributes:** `attr(name, fallback = "")`, `hasAttr(name)`, `setAttr(name, value)` (returns this node), `removeAttr(name)`.
  * **Text:** `text` is the descendants' text and CDATA joined together (comments are not included; for a node that is not an element, `value`). Assigning to it replaces the children with that one string. `childText(path, fallback = "")` is `element(path).text` (`fallback` if there is no such element).
  * **Searching:** `elements(path = "*")` is an array of child elements, and `element(path)` is the first of them (`null` if none). `path` can be joined with `/` to specify grandchildren and below (`"order/item"`). `descendants(name = "*")` returns the descendant elements in document order. `"*"` matches any name, and a name without a prefix is also compared with the names with their prefixes removed (`"item"` also matches `<ns:item>`; namespace URIs are not examined).
  * **Modifying:** `addElement(name, text = "")` (returns the added element), `addText(text)`, `addCData(text)`, `addComment(text)`, `append(node)` (these return this node), and `remove(node)` (`true` if it was removed).
* **`xml.element(name, text = ""): XmlNode`:** Creates an element (the root of a new document, or an element to `append` later).
* **`xml.parse(text): XmlNode`:** Parses and returns the root element. The XML declaration, `<!DOCTYPE>` (including the internal subset), processing instructions, and comments outside the root are skipped. The entity references `&lt;` `&gt;` `&amp;` `&quot;` `&apos;` and the character references `&#…;` / `&#x…;` are turned back into characters (other entity references, and character references beyond the Unicode range (`0x10FFFF`), are left as they are). Text nodes that consist only of whitespace (line breaks and indentation) are discarded. Errors such as a mismatched end tag are errors with the line and column.
* **`xml.stringify(node, indent = 2, declaration = false, encoding = "utf8"): string`:** Writes out. `indent` is the number of indentation spaces (0 means no line breaks). Inside an element that has text or CDATA as children, no indentation is added so that the text does not change (`<name>a<b>b</b>c</name>` is one line). An element with no children is `<a/>`. `&` `<` `>` in text, and `"`, line breaks, and tabs in attribute values, are turned into references. With `declaration`, an XML declaration is added at the start (`encoding` is the name for `encoding`: `UTF-8`, `Shift_JIS`, `EUC-JP`, `ISO-2022-JP`, `UTF-16`).
* **`xml.read(p, encoding = "auto"): XmlNode`:** With `encoding` `"auto"`, the encoding is decided in this order: the BOM, the `encoding` of the XML declaration (`Shift_JIS`, etc.), and whether the bytes are valid UTF-8.
* **`xml.write(p, node, indent = 2, encoding = "utf8")`:** Writes with an XML declaration.
* **VBA:** `XmlNode` is a class module (children are held in an array whose capacity doubles, and `children` returns a copy of it), and the functions are emitted to `RAS_Xml`.

#### 15.4.8 Timing (`console.time` / `timeLog` / `timeEnd`)

```typescript
console.time("Totals");
// …
console.timeLog("Totals");     // Totals: 125.0ms (keeps timing)
console.timeEnd("Totals");     // Totals: 310.0ms (ends)
```

* If the label is omitted, it is `"default"`. The time elapsed since `console.time` is written in the form "label: 12.3ms" to the Immediate window (`Debug.Print`; the debug console in debug runs). `timeEnd` ends that label. For a label that was not started: "Timer 'label' does not exist".
* In VBA, the runtime's `RAS_ConsoleTime` / `RAS_ConsoleTimeLog` are used (measured with `Timer`; resolution of a few milliseconds; it works across midnight).


---

## 16. Editor support (IntelliSense) and documentation comments

### 16.1 Documentation comments (JSDoc style)

Documentation comments use the JSDoc style (`/** ... */`).

```typescript
/**
 * Returns the last row of the given column.
 *
 * Returns `1` for an empty column.
 * @param col Column number (1-based; matches Excel's column numbers)
 * @returns The row number of the last row
 * @example
 * const last = Sheet1.lastRow(2);
 * @see {@link firstEmptyRow}
 */
export function lastRow(this: Excel.Worksheet, col: int = 1): int { ... }
```

#### 16.1.1 Targets

A `/** */` written immediately before a declaration is treated as that declaration's documentation. The declarations are functions, extension methods, classes, class members, interfaces, module-level `const` / `let`, external functions declared with `declare`, and declarations in type definitions (`.d.ras`).

#### 16.1.2 Supported tags

| Tag | Purpose |
|---|---|
| (body) | The summary. The first paragraph is shown as the summary in the completion list, and the full text in quick info. Markdown can be used |
| `@param name description` | Describes an argument. Shown as the description of that argument in parameter info |
| `@returns description` | Describes the return value |
| `@template T description` | Describes a generic type parameter (§2.4) |
| `@throws description` | Errors that may be raised |
| `@example` | A usage example (shown as a code block) |
| `@remarks` | Additional notes |
| `@deprecated description` | Deprecated. Shows a strikethrough and a warning at use sites |
| `@see` / `{@link name}` | A link to a related item. In quick info, `{@link}` becomes a link that jumps to the definition |
| `@since` | The version in which it was added |
| `@property` | Only for members with arguments in type definitions (`.d.ras`). Indicates that the member is a property with arguments rather than a method, and allows assignment to the call form (`listBox.selected(i) = true`, `ws.cells(1, 2) = v`) (§3.6.3) |
| `@emitAs name` | Only for properties in type definitions (`.d.ras`). In generated code, refers to the property `name` instead of this property. Used when there is a successor property that returns the same value and works in more cases (`Range.Count` → `CountLarge`, because `count` gives an error for ranges larger than the Long limit, such as `cells` of a whole sheet). The source keeps the original name (`count`) |

* JSDoc type annotations (the `{string}` of `@param {string} x`) are ignored. The type annotations in the code are authoritative for types.
* A warning is given when the name in `@param` does not match the actual argument name.
* The warning for an `export`ed declaration without a documentation comment is disabled by default (enable it with `[lint] require-docs = true` in `ras.toml`).

#### 16.1.3 Output to VBA

* The summary of a function's or class's documentation comment is emitted as a `'` comment immediately before the declaration in the generated VBA (characters that the code page cannot represent are converted by the rules in §13.7).
* For a `Public` procedure, `Attribute <name>.VB_Description = "<summary>"` is emitted so that the description also appears in the VBE's Object Browser. However, `AddFromString` in live sync (§14.6) does not accept `Attribute` lines, so it is not emitted in live sync. It is emitted when going through `Import` and in offline writing (§14.9).
* Ordinary comments (`//`, `/* */`) are emitted as `'` comments at positions that the source map can map (`[build] keep-comments` in `ras.toml`; default `true`).

### 16.2 IntelliSense features

`ras lsp` provides the equivalent of VS Code's IntelliSense as standard LSP features.

| Feature | LSP method | Description |
|---|---|---|
| Member list (completion) | `textDocument/completion`, `completionItem/resolve` | After a `.`, shows the members of the receiver's type (RAS classes, COM types such as Excel, the built-in members of arrays and strings, and the array methods of collections (§4.4)) and the extension methods that apply. Members of COM types and globals are shown in camelCase (§15.3.1). At positions other than after a `.`, shows the variables, functions, types, keywords, and snippets in scope. Inside an argument list, also shows the names of named arguments (§16.2.1) |
| Quick info (hover) | `textDocument/hover` | Shows the signature in RAS syntax, the JSDoc (summary, arguments, return value, example), and the inferred type |
| Parameter info | `textDocument/signatureHelp` | Triggered by `(` and `,`; highlights the signature and the current argument, and shows the `@param` description of that argument. It is also shown for members added by RAS (`extend`; §9.4.1). For members that RAS gives an extra calling form (`range` of a sheet; §9.4.2), that form is shown as another signature (overload), and the one that fits the arguments is selected (3 or more arguments, or a first argument that is a number) |
| Excel formulas | Completion, hover, parameter info | Inside a `` fx`…` `` formula, shows completion, signatures, and descriptions of Excel worksheet functions (§2.7) |
| Go to definition / Go to type definition | `textDocument/definition`, `typeDefinition` | Also goes to the original definition for generics and extension methods |
| Find references | `textDocument/references` | |
| Rename | `textDocument/rename`, `prepareRename` | Rejected if the new name collides with another name differing only in case (§13.6) or is a VBA reserved word |
| Symbol list | `textDocument/documentSymbol`, `workspace/symbol` | Outline view and symbol search |
| Inlay hints | `textDocument/inlayHint` | The inferred types, the inferred type arguments of generics, and `byref` arguments at the call site (shown as `byref`) |
| Semantic tokens | `textDocument/semanticTokens` | Colors `byref` arguments, extension methods, COM members, and so on, which the TextMate grammar cannot distinguish |
| Diagnostics | `textDocument/publishDiagnostics` | The linter rules of §6, and compile errors at sync time (§14.6) |
| Code actions | `textDocument/codeAction` | Quick fixes (rewrite host names written in VBA spelling to camelCase (§15.3.1; at that spot only / throughout the file; also responds to `source.fixAll` on save), add the `import` for a function or extension method that is not imported, replace a literal passed to a `byref` argument with a temporary variable, add `as` to a narrowing conversion, etc.) |
| CodeLens | `textDocument/codeLens` | The state of optimizations applied (inlining, bulk transfer, loop fusion, `DoEvents` insertion), "Show generated VBA", "Run in Excel" and "Debug run" for functions that can be started on their own, and "Run in Excel" and "Debug run" at the top of a form's code-behind (§14.10.7, §14.11.8) |
| Formatting | `textDocument/formatting`, `rangeFormatting` | The same as `ras fmt`. However, before formatting, the same fixes as `ras check --fix` (§6 rule 14) are applied |
| Folding | `textDocument/foldingRange` | |

#### 16.2.1 Member list details

* **Order:** The type's members are shown first, then extension methods. Extension methods get an icon and an "(extension)" label.
* **Candidates that are not imported:** The `export`ed functions and extension methods of modules in the project that are not yet imported are also offered, and committing one adds the `import` statement automatically.
* **`any` / `object` types:** They have no static type, so no member list is shown (a hint says that this will be late binding).
* **Enum constants:** Constants of COM enums such as `xlUp` are shown first at argument positions where the expected type is the enum.
* **Named arguments:** In the argument list of a function, method, constructor, extension method, or Excel / VBA member that has a declaration, when the cursor is at the start of an argument (right after `(` or `,`), the names of the arguments not yet specified are shown at the top of the list in the form `name:`, and committing inserts `name: ` (§3.3). Arguments passed by position, arguments passed by name, rest parameters, and the `this` argument of an extension method are excluded. After a named argument, only argument names are shown. The list is also opened by typing `(` and `,` (in that case, only argument names are shown).
* **Decorators:** After `@`, the decorators that can be put on the declaration that follows are shown (they differ for functions, functions of `declare module`, classes, and loops; those that cannot be written in a test file or a form's code-behind are left out). Committing one that takes arguments (such as `@on`) inserts the parentheses too, as in `on("")`, puts the cursor inside them, and opens the list again.
* **Event names:** Inside the string of `@on("…")`, the `Target.Event` names the file can receive are shown (in a sheet's file, `Worksheet` and the controls on the sheet; in `ThisWorkbook`, `Workbook`; in a form's code-behind, `UserForm` and the controls; and also the module variables and class fields that hold objects with events; §12.2). Inside the string of `x.on("…")` / `x.addEventListener("…")`, the events of the type of `x` are shown (for an array or a collection, those of its elements; §12.2.3). Inside other strings and comments, nothing is shown. The list is also opened by typing `@`, `"`, and `'`.
* **Lazy loading of documentation:** At the list stage, only names and types are returned; the JSDoc body is returned by `completionItem/resolve`.

#### 16.2.2 Quick info details

* Functions: the signature in RAS syntax, the JSDoc, whether it is `inline`, and whether it was selected for automatic inlining.
* Variables: the inferred type. The emitted VBA type is also shown (for example, `int` → `Long`).
* Extension method calls: the defining module and the call form emitted to VBA (for example, `StrUtil.isBlank(name)`).
* Generics: the inferred type arguments and the emitted implementation name (for example, `maxOf__Long`).
* Members of COM types: the type library's help string and a link to Microsoft's reference (`@see`). The VBA spelling is also shown (for example, `// VBA: Worksheet.Cells`).

#### 16.2.3 Type definitions for Excel and others

* The bundled Excel / Office / VBA standard type definitions (`.d.ras`, §15.3) carry JSDoc. The JSDoc content is generated by `ras typegen`, which takes in the type library's help strings and member argument names and adds `@see` links to Microsoft's reference pages. The text of the reference itself is not bundled (for licensing reasons).
* The same rules apply to type definitions for ADODB and others generated with `ras typegen`.

#### 16.2.4 Responsiveness

* So that completion works even on incomplete code while typing, the parser performs error recovery and always builds a syntax tree (lossless CST) (§17.1).
* Analysis is incremental computation (`salsa` in §17.1) and recomputes only the changed files and their dependents.
* Goal: responses to completion, hover, and parameter info within 50 ms in a 100,000-line project (a target value).
* The optimizations (§8 to §10) are not run on IntelliSense's response path. The optimization results for CodeLens are computed in the background and updated when done.

#### 16.2.5 Find references and rename details

* **Targets:** Functions, methods, accessors, extension methods, `declare` functions; classes, interfaces, structs, enums, type aliases; fields, struct fields, enum values; module-level variables and constants; local variables and arguments (including lambda arguments). It can be started both from the declaration and from a use site.
* **What counts as a reference:** Names and members in expressions; type names in type annotations, `new`, `as`, `implements`, etc.; `import { name }`; argument names of named arguments; keys of struct object literals; and function names in `@onError(function)` / `@fallback(function)`. A rename also rewrites `@param name` in the documentation comment of an argument. The shorthand `{ x }` of an object literal is rewritten to `{ y: x }` (renaming the field) / `{ x: y }` (renaming the variable).
* **Renamed together:** A getter and setter; an interface member and the same-named members of the classes that implement it (including further implementations).
* **Aliases at import:** A rename cannot be started from a use of `b` in `import { a as b }` (renaming from the original declaration gives `import { a2 as b }`, and uses of `b` stay as they are).
* **What cannot be renamed:** Declarations in type definitions (`.d.ras`) and in the RAS standard library (Excel / VBA names); form controls (change them in `forms/<name>.form.json`); `declare` functions without `@alias` (the DLL's function name); constructors; `this`; fields of anonymous object types and tuples.
* **New names that are rejected:** A name that is not an identifier; a RAS keyword or basic type name; a VBA reserved word (§13.6); a name starting with `RAS_`; a name that differs from another identifier in the project only in case (§13.6, §6 rule 6); a name already declared in the same scope; and a name that after the change would hide another declaration or be hidden by one (a name that the module uses as an Excel / VBA global, the same name as a local variable of a function where it is used, etc.). When rejected, the reason is shown and nothing is rewritten.

#### 16.2.6 Semantic tokens

* The token types are the LSP-standard `namespace` / `type` / `class` / `enum` / `interface` / `struct` / `typeParameter` / `parameter` / `variable` / `property` / `enumMember` / `function` / `method`. The modifiers are the standard `declaration` / `readonly` / `static` / `defaultLibrary` (names from the bundled type definitions: Excel / VBA members and globals) / `deprecated` (declarations with `@deprecated` in the JSDoc), plus RAS's own `byref` (an argument passed by reference) / `extension` (an extension method).
* An extension method called with `.` gets `extension` on `method`. The VS Code extension has default settings that show `byref` underlined and `deprecated` struck through.

#### 16.2.7 Candidates that are not imported

* The candidates are names `export`ed by other modules of the project (excluding form code-behind) that are not yet in the scope of the current module. Extension methods are offered after a `.`, and only those that apply to the receiver's type.
* The `import` added on commit goes at the end of the list of names if there is already an `import { … }` from the same module; otherwise on the line after the last `import` (or at the top of the file if there is no `import`), using a path from the project folder (`src/util`, `src/lib/str`; §12.1.3).
* By the same rules, a quick fix that adds an `import` is offered for the errors "name not found" (functions, variables, classes, enums), "type not found", and a member not found as an extension method.

---

## 17. Reference implementations and libraries used

Selection policy: it can be bundled into a single static binary; the license is permissive, such as MIT / Apache-2.0; and maintenance is ongoing. GPL implementations are used only as design references, and their code is not reused. The version and license of each library are checked when it is adopted.

### 17.1 The compiler itself (Rust)

| Purpose | Choice | Reason / notes |
|---|---|---|
| Lexing | `logos` | Generates a fast lexer |
| Syntax tree | `rowan` | rust-analyzer's lossless CST. It preserves whitespace and comments, so it suits the formatter, the LSP, and retrieving JSDoc |
| Incremental computation | `salsa` | Query-based incremental computation used in rust-analyzer. The basis of the LSP's responsiveness (§16.2.4) |
| Parsing | Hand-written recursive descent | References: `oxc_parser` (a fast TS parser written in Rust; handling of the TS grammar), Biome's JS/TS parser (error recovery on a `rowan`-style CST), and rust-analyzer's parser (building trees with an event-based approach). RAS has its own syntax such as `byref` / `inline`, so an existing TS parser is not reused |
| Position conversion | `line-index` | From rust-analyzer. Converts between byte positions and the LSP's UTF-16 positions |
| JSDoc parsing | In-house | Reference: oxc's JSDoc parsing implementation |
| Formatter | In-house (intermediate representation + printer approach) | References: Biome's `biome_formatter` and Prettier's design |
| CLI error display | `annotate-snippets` | Error display with source in the same format as rustc |
| CLI arguments | `clap` | |
| Configuration files | `toml`, `serde` | `ras.toml` |
| File watching | `notify`, `notify-debouncer-full` | `ras watch` |
| Parallelism | `rayon` | Parallel code generation per module |
| Code page conversion | `encoding_rs` | Conversion to CP932 (`Shift_JIS`, equivalent to Windows-31J) and others, and detection of characters that cannot be represented (§13.7) |
| CRC32 | `crc32fast` | The same CRC-32 as the Bridge side's `RtlComputeCrc32`; used to check content hashes (§14.6) |
| Testing | `insta` (snapshots), `proptest`, `cargo-fuzz` | Snapshot tests of RAS → VBA output, and fuzzing of the parser |

### 17.2 LSP

| Purpose | Choice | Reason / notes |
|---|---|---|
| LSP transport layer | `lsp-server` + `lsp-types` | rust-analyzer's synchronous LSP foundation. It lets us control the thread design combined with `salsa` ourselves |
| Alternative | `tower-lsp-server` | An asynchronous (tokio) high-level framework (a community fork of the original `tower-lsp`). An alternative if `lsp-server` turns out to be too much to implement |

### 17.3 Offline writing (§14.9)

No Rust library that can **write** `vbaProject.bin` was found (`ovba` is read-only), so we built our own. Reading and writing `vbaProject.bin` (CFB, MS-OVBA, module sources, and the designer storage of user forms) is shared with xljs and lives in the `vba` module of spreadsheet-core (`umya_spreadsheet::vba`). What remains in `crates/ras-ovba` is the byte-preserving manipulation of OPC packages (`pack` / `unpack`, adding, copying, deleting, and renaming sheets, creating an empty workbook, and reading `.xlsb`) and the RAS-specific parts (the markers of the managed region, and detecting generated forms).

| Purpose | Choice / reference | Notes |
|---|---|---|
| Reading and writing OPC (zip) | `zip` | Unchanged entries are raw-copied without recompression |
| Reading and writing compound files (CFB) | `cfb` | Storage and stream operations for `vbaProject.bin` |
| MS-OVBA compression and decompression | In-house (`vba::compression` in spreadsheet-core) | References: Kavod.Vba.Compression (C#, MIT), NetOfficeFw/VbaCompression (C#), Beakerboy/MS-OVBA-Compression (Python) |
| Procedure for generating `vbaProject.bin` | In-house (`vba` in spreadsheet-core) | References: Beakerboy/vbaProject-Compiler (Python; generates `vbaProject.bin` from source), NetOfficeFw/vbamc (C#; a compiler that generates `vbaProject.bin`) |
| For read verification and tests | `ovba` (Rust, read-only) | Used for cross-checking by re-reading the written `vbaProject.bin` with another implementation (§14.9.3; the tests of `vba` in spreadsheet-core and the tests of `crates/ras-ovba`). The VBA reading part of `calamine` is also a reference |
| Verification tool | oletools (`olevba`, Python) | Analyzes the output files in CI and checks that the source and the `dir` stream are consistent |
| OPC part layout | Reference: XlsxWriter's `add_vba_project` | How to write `[Content_Types].xml` and the relationships |
| User forms (§14.11) | Port of `internal/vba/userforms` from xlflow (Go, MIT) | FormSpec, validation, generation and reading of MS-OFORMS designer storage, and images (`StdPicture`). No compatibility with xlflow is kept (`kind` is only `ras.userform`) |
| Specifications | [MS-OVBA], [MS-CFB], [MS-VBAL], [MS-OFORMS] | Primary sources. The implementation treats them as authoritative |

### 17.4 Windows integration (live sync §14.1–14.8, `ras typegen`)

| Purpose | Choice / reference | Notes |
|---|---|---|
| Win32 API and COM | `windows` | Shared memory (`CreateFileMappingW`), ROT (`GetRunningObjectTable`), `IDispatch`, `ITypeLib` / `ITypeInfo` (`ras typegen`) |
| `IDispatch` calls | Thin in-house wrapper | The `windows` crate has only low-level APIs, so calls by name (`GetIDsOfNames` → `Invoke`) and `VARIANT` conversion are written in-house |
| VBE manipulation and sync approach | References: Ariawase's `vbac.wsf` (VBA export/import), Rubberduck (C#, GPL-3) | Rubberduck is GPL, so it is a design reference only |

### 17.5 References for language design and static analysis

| Reference | Purpose |
|---|---|
| [MS-VBAL] (VBA language specification) | Primary source for the semantics of the output VBA (evaluation order, type conversion, default members, etc.) |
| Rubberduck's list of inspections | Checking the coverage of VBA pitfalls (§13) and linter rules (design reference only) |
| twinBASIC | Design reference for extending a VBA-compatible language (generics, etc.) (commercial; reference only) |
| TypeScript / C# language specifications | Syntax (TS), and the semantics of numeric types, extension methods, and generics (C#) |

### 17.6 VS Code extension

| Purpose | Choice | Notes |
|---|---|---|
| LSP client | `vscode-languageclient` | Only launches `ras lsp --stdio` (§7.4) |
| TextMate grammar | Derived from microsoft/TypeScript-TmLanguage | Adds `byref` / `byval` / `inline` / `noinline` / `resume` and numeric literal suffixes |
| Bundling and packaging | `esbuild`, `@vscode/vsce` | |

---

## 18. Open issues

None at present.

### Decided

* The implementation language is Rust (§7.2).
* Excel for Mac is out of scope (§1).
* Offline writing is supported from the first release (§14.9).
* 2-D arrays that come from a Range are 0-based, and are rebased with zero copy (§9.2.1).
* Numeric types are C#-style (`short` / `int` / `long` / `float` / `double`). `number` is removed (§2).
* C#-style extension methods are supported (§3.2).
* `DoEvents` is inserted automatically, with thinning, in long-running loops (§10.4).
* Access / Word are not supported for the time being (§1).
* Generics are emitted as separate functions and classes for each type argument used in the project (§2.4).
* The basic container for data is a struct that is converted to a `Type`. Object literals, tuples, and destructuring are provided as struct syntax, and a `Map` whose values are structs is replaced by a class by the compiler (§2.5).
* Excel / VBA / Office members and globals are referenced in camelCase, and the generated VBA uses the type library's spelling. The VBA spelling is also accepted, but gives a warning and can be rewritten automatically (§15.3.1).
* Array methods on host collections are expanded into `For Each`, and the result is returned as an array (§4.4).
* The code-behind of a user form is written in RAS (`forms/<Name>.ras`) and compiled into the form's code module. Events are received with `@on("<control>.<event>")`, and `this` represents the form. `ras form pull` converts the VBA code to RAS (§14.11.2, §14.11.6).
* Sync (live sync and `ras pack`) converts the workbook's hand-written standard modules, sheet / `ThisWorkbook` code, and forms made in the VBE to RAS and imports them, and replaces whatever could be converted completely with RAS-generated code (§14.7.1). The approach of moving to RAS management is implemented before the approach of syncing unmanaged modules two-way in `vba/` (§14.7).
* Tests are written in vitest style (`describe` / `test` / `expect`) in `test/*.test.ras`, separate from the main code. The annotation (`@test`) approach is not adopted. `describe` / `test` are allowed only at top level and inside `describe`, and their names are string literals so that they can be enumerated without running. The default run target is the Excel stand-in, and for each test the workbook is returned to the state after `beforeAll` (§14.12).
* RAS files and VBA modules correspond one to one (§12.1.1). The code of sheets and `ThisWorkbook` is written in `<code name>.ras` and `ThisWorkbook.ras` under `objects/`, which corresponds to "Microsoft Excel Objects" in the VBE, and the whole document module is generated from that file. Events are received with `@on("Worksheet.<event>")` / `@on("Workbook.<event>")`, and `this` represents the sheet (workbook). Anything VBA cannot place in a document module is an error (§12.2). As before, a file can contain multiple classes, and a class module is generated for each class.
* Events of ActiveX controls on a sheet are received with `@on("<control name>.<event>")` in that sheet's file (§12.2.1). No syntax corresponding to `WithEvents` is provided; a variable or field that has an `@on("<variable name>.<event>")` handler is emitted as `WithEvents` (§12.2.2).
* When a RAS-generated module is edited in the VBE, it is compared with the last-written code per procedure, and added procedures are imported into the RAS file. Rewriting or deleting generated code is treated as drift (§14.7.3).
* Adding, duplicating, deleting, and renaming sheets is not done by creating or deleting files in `objects/`, but with commands that change the workbook and the files together (`ras sheet`, the VS Code commands). This is because the heading name and position can be specified, and a sheet is never created by a typo in a file name (§14.16). The code of a sheet duplicated in Excel is not deleted; sync duplicates the source file (§14.7.2).
