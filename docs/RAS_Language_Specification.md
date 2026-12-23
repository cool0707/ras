# RAS 言語仕様書（Draft v0.9）

---

## 1. 設計思想・基本方針

* **ターゲット:** 標準VBA（`.bas`, `.cls`、および Excel のドキュメントモジュール `ThisWorkbook` / シートモジュール）へ変換するトランスパイル言語。
* **シンタックス:** TypeScriptのサブセット＋VBA固有仕様を吸収する最小限の拡張。既存のTS系エディタ資産（TextMate Grammar等）を流用しやすい構文を維持する。追加キーワードは `byref` / `byval` / `inline` / `noinline` / `resume` のみとし、それ以外の拡張はデコレータ（`@xxx`）と TS 既存構文（`declare module`, `using` 等）の転用で表現する。
* **静的検証の委譲:** 厳密な型チェックや制約の検証はRAS側（コンパイラ兼LSP）が担う。
* **ボイラープレートゼロ:** VBA で「毎回書くべき定型コード」「知らないと踏む罠の回避コード」は、ユーザーが書かずともコンパイラが自動で挿入する（§12, §13）。
* **速度はコンパイラの責務:** VBA は関数呼び出し・COM 呼び出し（セルアクセス）・`Variant` 演算・遅延バインディングが遅い。RAS ではユーザーが素直に書いたコードを、コンパイラがインライン展開・一括転送・具体型化によって高速な VBA に変換する（§8, §9）。
* **対象環境:** Windows 版 Excel（Office 2007 以降、32bit / 64bit）。**Access / Word 等の他の Office ホストは当面サポートしない。Mac 版 Excel は対象外**とする（Mac 固有の `#If Mac` 分岐・`Lib` パス・AppleScript 連携等は生成しない）。
* **出力 VBA は読める状態を保つ:** 生成コードは人間がデバッグ可能であること。各ステートメントには元の RAS ソース位置を辿れるソースマップを持つ（§14.8）。

---

## 2. 型システムと変数宣言

* **変数・定数宣言:** `let`（再代入可能）および `const`（再代入不可）を使用する。

### 2.1 基本データ型とVBA型の対応

TypeScript の `number` 型は存在しない（`number` と書いた場合は「`int` または `double` を使う」旨のエラー）。数値型は C# の名前に揃える。

| RAS 型 | VBA 型 | サイズ | 備考 |
|---|---|---|---|
| `byte` | `Byte` | 8bit 符号なし | |
| `short` | `Integer` | 16bit | |
| `int` | `Long` | 32bit | 整数リテラルの既定型 |
| `long` | `LongLong` | 64bit | 64bit Office 専用。32bit を含むターゲットでは `#If Win64` ガード外での使用をエラー（§11.3） |
| `float` | `Single` | 32bit 浮動小数点 | |
| `double` | `Double` | 64bit 浮動小数点 | 小数リテラルの既定型 |
| `currency` | `Currency` | 64bit 固定小数点 | |
| `decimal` | `Variant`（`CDec`） | 96bit | VBA に `Decimal` 型の変数宣言は無いため `Variant` に格納 |

| RAS 型 | VBA 型 | 備考 |
|---|---|---|
| `ptr` | `LongPtr`（VBA7）/ `Long`（VBA6） | ポインタ・ハンドル。§11 参照 |
| `currency` | `Currency` | |
| `date` | `Date` | |
| `byte` | `Byte` | |
| `string` | `String` | |
| `boolean` | `Boolean` | |
| `any` | `Variant` | 型不明・異種混在 |
| `cellValue` | `Variant` | セルの値。エラー値（`#N/A` など）のことがある `any`。§2.6.6 |
| `object` | `Object` | 遅延バインディング |
| `A \| B`（ユニオン型） | `Object` / `Variant` | メンバーがすべてオブジェクト型なら `Object`、それ以外は `Variant`。§2.6 |
| `Excel.Range` 等 | `Range` 等（事前バインディング） | ホスト型ライブラリ由来。§15.3 |
| RAS の `class` | 生成クラス名 | |
| `struct` / `{ a: A; b: B }` / `[A, B]` | `Type`（ユーザー定義型） | 値型。§2.5 |
| `T[]` | `T()` の動的配列 | §13 の配列規則参照 |

### 2.2 数値リテラル

| 書き方 | 型 | VBA 出力 |
|---|---|---|
| `123` | `int`（`int` に収まらない場合は `long`） | `123&` |
| `123L` | `long` | `123^` |
| `1.5`, `1e3`, `2d` | `double` | `1.5#` |
| `1.5f` | `float` | `1.5!` |
| `1.5m` | `decimal` | `CDec("1.5")` |
| `0xFF` | `int` | `&HFF&` |
| `0cA`, `0cAA`, `0cXFD` | `int`（列番号。`A` = 1） | `1&`, `27&`, `16384&` |

* **列番号のリテラル（`0c`）:** `0c` の後ろに Excel の列の文字を書くと、その列番号（1 始まり）の `int` になる（`ws.cells(r, 0cAA)` は `ws.Cells(r, 27&)`）。大文字・小文字は区別しない。`0cXFD`（16384、Excel 2007 以降の最後の列）を超える値、列の文字以外（`0c1`、`_` の区切り）は構文エラー。型サフィックスは付けられない（`L` も列の文字になる）。範囲にも使える（`for (const c of 0cB..0cE)` は B〜D 列）。
* VBA の整数リテラルは値が小さいと `Integer` 型になり、`300 * 200` が `Integer` 演算で溢れる。RAS は**数値リテラルに常に型サフィックスを付けて出力**し、この罠を回避する。
* `short` / `byte` 型の変数への代入は、定数がその型の範囲内であれば暗黙に許可する（C# と同じ）。

### 2.3 数値演算と型変換

C# の規則に従う。

* **二項演算の型:** 両辺の型を次の順で「大きい方」に揃えて演算する: `int` < `long` < `float` < `double`（`currency`, `decimal` は混在時に明示キャストを要求）。`byte` / `short` 同士の演算は `int` に昇格する（VBA の `Integer * Integer` が `Integer` のまま溢れる罠を、`CLng` を挿入して回避する）。
* **整数同士の `/`:** 整数除算（0 方向への切り捨て）。VBA の `\` に変換する（オペランドが整数型なので VBA の丸めは発生しない）。実数除算にしたい場合は片方を `double` にする。
* **`%`:** 整数同士なら VBA の `Mod`（符号は被除数に従い、C# と一致）、実数を含む場合はランタイム `RAS_FMod`。`RAS_FMod` は C の `fmod`・JavaScript の `%` と同じ正確な剰余で、`a / b` を計算しないため、商が大きくても溢れない（`1e308 % 1e-10`）。
* **オーバーフロー:** 整数演算の溢れは実行時エラー（VBA のエラー 6）。定数式の溢れはコンパイルエラー（C# の `checked` 相当）。
* **暗黙の型変換:** 拡大変換（`byte`→`short`→`int`→`long`、`int`→`double`、`float`→`double` 等）のみ暗黙に許可する。縮小変換は `x as int` で明示する（TS の `as` 構文を流用）。
* **実数→整数の変換は切り捨て:** VBA の `CLng` は銀行丸めのため、`x as int` は `CLng(Fix(x))` に変換して C# と同じ 0 方向切り捨てにする。丸めたい場合は `Math.round(x)`。

* **具体型出力の原則:** 型が静的に確定する変数・引数・戻り値は具体型で宣言する（`Variant` は約2倍以上遅いケースがあるため）。型が `any` の箇所のみ `Variant` を使う。
* **`Set` の自動解決:** オブジェクト型の代入には型情報から `Set` を自動付与する。`any` 型への代入で右辺の型が静的に決まらない場合は、ランタイムヘルパ `RAS_Assign`（`IsObject` で分岐）を使用する。
* **型推論:** 初期化式の型をそのまま使う（`let x = 1` は `int`、`let y = 1.5` は `double`）。

### 2.4 ジェネリクス

関数・拡張メソッド・クラスに型パラメータを使える。VBA にジェネリクスは無いため、**プロジェクト内で実際に使われている型引数の組み合わせごとに、別の関数・クラスとして出力する**（単相化）。`Variant` 版の共通実装は出力しない。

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

**出力VBAコード:**
```vba
Public Function maxOf__Long(ByRef this_() As Long) As Long
    ' ...
End Function

Public Function maxOf__String(ByRef this_() As String) As String
    ' ...
End Function
```
クラスは `Stack__Range.cls` のように型引数ごとに1つのクラスモジュールを出力する。

#### 2.4.1 規則

* **型引数の決定:** 呼び出し時の型引数は、引数の型から推論する。推論できない場合は `f<int>(...)` のように明示する。決まらなければエラーにする。
* **出力する組み合わせ:** プロジェクト内の全呼び出し（他のジェネリック関数の中からの呼び出しを含む）を推移的にたどり、到達した組み合わせだけを出力する。一度も呼ばれないジェネリック関数は何も出力しない。それが `export` されている場合は情報を表示する。
* **名前:** `元の名前__VBA型名[_VBA型名...]` とする（例: `maxOf__Long`、`Map__String_Long`）。配列は `Arr` を付ける（`T = int[]` なら `__LongArr`）。名前が VBA の識別子長の上限（255 文字）を超える場合は、短縮名とハッシュを使う。
* **同じ VBA 型の共有:** 型引数が違っても、出力される VBA の型表記が同じになる組み合わせ（例: `any` と `decimal`、遅延バインディングの `object` 同士）は1つの実装を共有する。
* **マクロ入口・外部からの呼び出し:** ジェネリック関数は、マクロ入口・`@on`・`Application.Run` の対象にはできない（エラー）。外から呼ばせたい場合は、具体型の非ジェネリック関数で包む。
* **`Set` と比較演算:** `Set` の要否（§2）、`==` を `Is` と `=` のどちらにするか（§13.2）、`Variant` 経由の変換が必要かは、展開後の具体型ごとに決める。各実装は具体型のコードとして最適化され、インライン展開（§8）の対象にもなる。
* **型パラメータの制約:** `T extends 型` で制約を書ける。標準で次の制約を用意する。
  * `Comparable`: `<`, `>` 等が使える型（数値型・`string`・`date`・`currency`）
  * `Numeric`: 算術演算が使える型
  * `ObjectType`: オブジェクト型（`Set` で代入する型）
  
  制約を満たさない型引数はコンパイル時にエラーにする。
* **無限展開の禁止:** 呼び出しのたびに型引数が大きくなる再帰（`f<T>` の中で `f<T[]>` を呼ぶ等）はエラーにする。
* **既定の型引数:** クラス・インターフェイスの型パラメータには `T = 型` で既定の型引数を書ける。型引数を省略して書いた型はその型引数になる（`interface Sheets<T = Worksheet | Chart>` の `Sheets` は `Sheets<Worksheet | Chart>`）。既定の型引数を持つ型パラメータより後ろの型パラメータにも既定の型引数が必要（`E0171`）。関数の型パラメータには書けない（型引数は引数から推論する）。
* **コード量の警告:** 1つのジェネリック定義から出力される実装数が閾値（既定 16）を超えたら警告する。展開後のプロシージャ・モジュールのサイズ制限は §13.8 の規則で検査する。
* **ラムダ:** ジェネリック関数内でクラス化されるラムダ（§4.1）も、型引数の組み合わせごとに別のクラスとして出力する。

### 2.5 構造体・オブジェクトリテラル・タプル・分割代入

複数の値をまとめる入れ物は、VBA の `Type`（ユーザー定義型）に変換する。`Type` はフィールドの位置がコンパイル時に決まり、生成時にメモリ確保も参照カウントも起きないため、クラス（`New` ごとに COM オブジェクトを生成）や `Scripting.Dictionary`（遅延バインディングとハッシュ検索）より軽い。配列にすると要素が連続した領域に並ぶ。

#### 2.5.1 構造体とオブジェクトリテラル

```typescript
struct Point { x: int; y: int; name?: string; }

function make(x: int, y: int): Point {
    return { x, y };              // name は省略（`?` 付きのフィールドだけ省略できる）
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

* オブジェクトリテラル `{ a: 1, b: x }`（省略記法 `{ x, y }` を含む）は、期待される型が構造体のとき、その構造体の値になる。フィールドの過不足・型の不一致はコンパイル時にエラーにする。`name?: T` と宣言したフィールドだけ省略でき、省略したフィールドは既定値（`0` / `""` / `false` / 空配列）になる。
* リテラルは代入先のフィールドへ直接書き込む（一時変数とコピーを作らない）。`return { ... }` は戻り値へ、`arr.push({ ... })` は配列の要素へ直接書き込む。右辺が代入先を参照している場合（`p = { x: p.y, y: p.x }`）だけ、一時変数に組み立ててから代入する。
* **大きさを指定した配列のフィールド:** 配列のフィールドのドキュメント コメントに `@bounds 下限 上限`（次元ごとに 1 組）を書くと、その大きさの配列になる（`/** @bounds 0 3 */ ax: short[];` は VBA の `Type` の `ax(0 To 3) As Integer`、`/** @bounds 1 3 0 1 */ cells: int[][];` は `cells(1 To 3, 0 To 1) As Long`）。構造体の値はその大きさで作られ、コピーでは配列もコピーする。VBA の `Type` の取り込み（§14.7.4）がこの形にする。
* 構造体は**値型**である。代入はコピーで、`const q = p; q.x = 1;` は `p` を変更しない（TypeScript のオブジェクトとは異なる）。関数には参照で渡す（`ByRef`）。

#### 2.5.2 無名のオブジェクト型

期待される型が無いオブジェクトリテラルは、フィールド名と値の型から決まる無名の構造体になる。型注釈にも `{ a: A; b: B }` の形で書ける。フィールドの名前と型が同じなら、書いた順序によらず同じ型である（1 つの `Type` にまとめて出力する）。

```typescript
const o = { count: 1, label: "two" };          // 型は { count: int; label: string }
function stats(xs: double[]): { min: double; max: double } { ... }
```

名前の付いた `struct` とは、フィールドが同じでも別の型である（代入できない）。

#### 2.5.3 タプル

`[A, B]` は位置でフィールドを持つ無名の構造体である。期待される型がタプルのとき、配列リテラルがその値になる。要素は整数リテラルの添字（`t[0]`）で参照する。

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

無名のオブジェクト型とタプルのフィールドに、型パラメータを含む型は使えない（`struct` を宣言する）。

#### 2.5.4 分割代入

`const` / `let` の宣言と `for...of` の変数に、オブジェクトパターン `{ a, b: 別名 }` と配列パターン `[a, , c]` を書ける。構造体・タプルのフィールド、配列の要素を取り出す宣言に展開する。入れ子のパターン・既定値・`...` には対応しない。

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

#### 2.5.5 構造体の配列

`T[]` の `T` が構造体のとき、`Dim a() As T` の配列になる。ループ内の `push` は容量倍増方式（§13.3）で、リテラルは要素へ直接書き込む。

`for (const p of ps)` は VBA では要素を `p` にコピーするが、ループ本体が `p` のフィールドを読むだけで、配列がループ中に変更され得ない場合は、コピーせず要素を直接参照する。

```typescript
for (const p of ps) total += p.x + p.y;
```

```vba
For ras_i = 0 To RAS_Len_Point(ps) - 1&
    total = total + (ps(ras_i).x + ps(ras_i).y)
Next ras_i
```

直接参照にしない（コピーする）のは、`p` 全体を使う（代入・関数に渡す）・`p` のフィールドを書き換える・ループ本体が配列自体に触れる、のいずれかの場合。配列が引数のときは、さらにループ本体が関数を呼ばず、配列の要素へ代入しないことを条件にする。

構造体の配列は `Variant` に入れられないため、長さはランタイムの `RAS_Len` ではなく、構造体ごとに生成する `RAS_Len_<型名>` で求める。同じ理由で `indexOf` / `includes` / `join` / `sort` / `reverse` は使えない（`findIndex` などコールバックを取るメソッドは使える。コールバックはアロー関数を直接書く）。

#### 2.5.6 値が構造体の `Map`

構造体は `Scripting.Dictionary` に入れられない。`Map<K, V>` の `V` が構造体のとき、コンパイラはこの型を、値を構造体の配列に並べ、Dictionary にはキー → 添字の対応だけを持たせるクラス（`RAS_StructMap__<K>_<V>.cls`、`K` と `V` の組み合わせごとに 1 つ）に置き換える。使い方は通常の `Map` と同じである（`get` / `set` / `has` / `delete` / `size` / `keys()` / `values()` / `clear()`）。

```typescript
const m = new Map<string, Point>();
m.set("a", { x: 1, y: 2 });
total += m.get("a").x;
```

* `get` は値のコピーを返す。登録されていないキーには、全フィールドが既定値の構造体を返す（`has` で確認する）。値を変更するときは、変数に取り出して書き換え、`set` し直す（`m.get(k).x = 1` はコピーへの代入になるためエラーにする）。
* 添字での参照（`m[k]`）には対応しない。
* マップ 1 つにつきオブジェクトは 1 つで、要素ごとのオブジェクト生成は起きない。

#### 2.5.7 構造体を使えない場所

VBA の `Type` は `Variant` に変換できず、クラスモジュールの公開メンバーにも出せない。次はコンパイル時にエラーにする。

* `any` / `object` への代入、`any` を受け取る関数（`console.log` を含む）へ渡すこと。フィールドを個別に渡す。
* クラスの `public` フィールド（`private` にする）、インターフェイスのメンバー。クラスのメソッドの引数・戻り値には使える（`Friend` で出力する）。
* 変数に入れる・引数として渡すアロー関数（クラスに変換されるもの。§4.1）の引数・戻り値・キャプチャ。
* 構造体の 2 次元配列、`null`。

参照を共有したい・`null` を持たせたい・`any` に入れたい場合は `class` を使う。

### 2.6 ユニオン型

いくつかの型のどれかの値を持つ型を `A | B` と書く。`any` と違い、使えるのはすべてのメンバーに共通する操作だけで、それ以外は型ガード（§2.6.4）で型を絞り込んでから使う。

```typescript
function describe(s: Excel.Worksheet | Excel.Chart): string {
    s.activate();                                  // 共通のメンバーは絞り込まずに使える
    if (s instanceof Excel.Worksheet) {
        return `${s.name}: ${s.usedRange.address()}`;  // ここでは s は Excel.Worksheet
    }
    return s.chartTitle.text;                      // ここでは s は Excel.Chart
}

function cellText(v: string | double): string {
    if (typeof v == "String") return v;            // v: string
    return v.toFixed(2);                           // v: double
}
```

**出力VBAコード:**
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

#### 2.6.1 型と格納先

* **VBA の型:** メンバーがすべてオブジェクト型（クラス・インターフェイス・ホストの型・`object`・`Map`・関数型）なら `Object`、それ以外は `Variant` に格納する。メンバーのアクセスは遅延バインディングになる。
* **正規化:** 入れ子のユニオン型は平らにし、重複したメンバーは除く。メンバーは値型・オブジェクト型の順に並べて表示する（`int | string` は `string | int`）。`any` を含むと `any`、`object` を含むと他のオブジェクト型は `object` にまとまる。
* **`null`:** `| null` はオブジェクト型を含むユニオン型にだけ書ける（`Excel.Range | string | null`）。`string | int | null` はエラー。
* **含められない型:** `void`、構造体（`Variant` に入らないため。§2.5.7）、型パラメータ、`wstr` / `astr`。
* 配列の要素・`Map` の値・型引数・型エイリアスにも使える（`type Shape = Circle | Square;`、`(Circle | Square)[]`、`Box<string | int>`）。

#### 2.6.2 代入と演算

* **代入:** メンバーのどれかに代入できる値は、ユニオン型に代入できる。ユニオン型の値は、すべてのメンバーを代入できる型に代入できる（`Excel.Worksheet | Excel.Chart` は `object` に代入できる）。
* **一部のメンバーだけが代入できる型への代入:** 警告（`W0306`）を出して代入する（`const ws: Excel.Worksheet = activeSheet;`）。VBA の `Set ws = ActiveSheet` と同じく、値が代入できないメンバー（グラフ シート）だったときは実行時エラーになる（値型なら VBA の暗黙の型変換）。`instanceof` / `typeof` で絞り込むか、`as` で変換すると警告は出ない。どのメンバーも代入できない型への代入はエラー。
* **数値の拡大変換:** メンバーの型そのものではなく拡大変換で入る値は、そのメンバーの型に変換して格納する（`string | double` に `1` を入れると `CDbl(1&)`）。`typeof` が格納した値の型名を返すため。
* **`==` / `!=`:** どれかのメンバーと比較できれば書ける。`Variant` に格納するユニオン型の比較では、値の種類（数値・文字列・真偽値・日付・エラー値・オブジェクト）が違えば等しくない（VBA の `=` のように変換したりエラーにしたりしない。ランタイム `RAS_UnionEq`）。エラー値（`#N/A` など）どうしはエラー番号で比べる。
* **大小比較・文字列の連結:** すべてのメンバーで使える場合だけ書ける（`int | double` どうしの `<`、`"a" + v`）。算術演算は絞り込んでから行う。
* **`as`:** どれかのメンバーとの間で変換できれば書ける（`v as double`）。
* **条件演算子・配列リテラル:** 型の異なる値からユニオン型は推論しない（`cond ? 1 : "a"` はエラー `E0302`）。`const x: string | int = ...` のように型注釈を付ける。

#### 2.6.3 メンバー

* **共通のメンバー:** プロパティ・メソッドは、すべてのメンバーの型に同じ名前のメンバーがあるときに使える。補完にも共通のメンバーだけを出す。値型を含むユニオン型のメンバーは参照できない（レシーバとしてユニオン型を受け取れる拡張メソッドは呼べる）。
* **プロパティ:** 型はメンバーごとの型のユニオン型になる。型がメンバーごとに異なるプロパティ、どれかで読み取り専用のプロパティには代入できない。
* **メソッド:** 引数は、すべてのメンバーのメソッドで受け取れなければならない。戻り値はメンバーごとの戻り値のユニオン型（どれかが `void` なら `void`）。名前付き引数は、どのメソッドでも引数の名前と順序が同じときだけ使える。ジェネリックなメソッドは呼べない。
* **一部の型にだけあるメンバー:** ホストの型（Excel など）のメンバーが一部のメンバー型にしかないときは、警告（`W0305`）を出し、それを持つ型のメンバーとして型を付けて遅延バインディングで呼ぶ（`activeSheet.cells(1, 1)` は `Excel.Range`。グラフ シートがアクティブなら実行時エラー）。RAS のクラスにしかないメンバーはエラー。
* **型定義にないメンバー:** どのメンバー型の型定義にもないホストのメンバーは、単独の型と同じく警告 `W0301` を出して遅延バインディングで呼ぶ。

#### 2.6.4 型の絞り込み

ローカル変数と引数は、条件式の型ガードで型が絞り込まれる。

| 型ガード | 条件が真のとき | 条件が偽のとき |
|---|---|---|
| `x instanceof T` | `T`（ユニオン型なら、`T` のインスタンスになりうるメンバー） | ユニオン型から `T` のメンバーを除いた型 |
| `typeof x == "名前"` | `TypeName` が「名前」になるメンバー（`"String"` → `string`、`"Long"` → `int` と列挙型、`"Worksheet"` → `Excel.Worksheet`） | それ以外のメンバー |

* **組み合わせ:** `!=` と `!` は真偽を入れ替える。`a && b` の `b`、`a || b` の `b` には `a` の結果が効く。`x instanceof A || x instanceof B` が真なら `A | B`。
* **効く範囲:** `if` の各分岐、条件演算子の各分岐、`while` / `for` の本体、`&&` / `||` の右辺。`if` の一方の分岐が `return` / `throw` / `break` / `continue` で抜けるときは、同じブロックの `if` より後ろの文にも効く。
  ```typescript
  if (!(s instanceof Excel.Worksheet)) return;
  s.cells(1, 1).value = 1;   // s: Excel.Worksheet
  ```
* **`any` / `object`:** `instanceof` で絞り込まれる（`activeSheet` など）。`any` は `typeof x == "String"` のような基本型の名前でも絞り込まれる。
* **絞り込まれないもの:** その範囲で代入（`=`・複合代入・`++` / `--`）される変数、モジュール変数・フィールド・`this`。絞り込まれた変数は `byref` 引数に渡せない（`E0415`。呼び出し先で書き換えられると絞り込みが成り立たなくなるため）。
* **`typeof` の名前:** `typeof` は VBA の `TypeName` と同じ名前を返す（`"String"`、`"Long"`、`"Double"`、`"Boolean"`、クラス名）。JavaScript の名前（`"string"`、`"number"` など）と比較すると一致しないため警告（`W0312`）。
* **生成する VBA:** 変数は宣言した型（`Object` / `Variant`）のままで、絞り込まれた箇所のメンバーも遅延バインディングで呼ぶ。`instanceof` は `TypeOf … Is`、`typeof` は `TypeName` になる。

#### 2.6.5 同梱の型定義のユニオン型

タイプ ライブラリが Object / Variant を返すメンバーのうち、実際に返る値の型が決まっているものは、同梱の型定義でユニオン型にしている。

| メンバー | 型 |
|---|---|
| `activeSheet`、`application.activeSheet`、`Workbook.activeSheet`、`Window.activeSheet` | `Excel.Worksheet \| Excel.Chart` |
| シートのコレクションの要素（`sheets(1)`、`for (const s of thisWorkbook.sheets)`、`Window.selectedSheets`、`sheets.add()`） | `Excel.Worksheet \| Excel.Chart` |
| `Worksheet.next`、`Worksheet.previous` | `Excel.Worksheet \| Excel.Chart` |
| `Shape.parent`、`Shapes.parent`、`ChartObject.parent`、`ChartObjects.parent`、`PageSetup.parent` | `Excel.Worksheet \| Excel.Chart` |
| `Chart.parent`（グラフ シートはブック、埋め込みグラフは `ChartObject`） | `Excel.Workbook \| Excel.ChartObject` |
| `Name.parent`（ブック単位の名前はブック、シート単位の名前はシート） | `Excel.Workbook \| Excel.Worksheet` |
| `Window.rangeFromPoint(x, y)` | `Excel.Range \| Excel.Shape` |
| `application.statusBar`（Excel が表示を管理しているときは `false`） | `string \| boolean` |
| `application.getSaveAsFilename(...)`（キャンセルは `false`） | `string \| boolean` |
| `application.getOpenFilename(...)`（キャンセルは `false`。`multiSelect` が `true` ならパスの配列） | `string \| boolean \| any[]` |

* **シートの種類:** シートのコレクションは `interface Sheets<T = Worksheet | Chart>` と宣言している（§2.4.1）。Excel 4.0 マクロシートは `Worksheet` オブジェクトとして現れる。ダイアログシート（`DialogSheet`）は型定義にないため、ダイアログシートを含むブックでは `instanceof Excel.Worksheet` の偽の分岐が `Excel.Chart` とは限らない。
* **`getOpenFilename` の配列:** Excel が返す配列は 1 始まりだが、RAS の配列はすべて 0 始まりのため（§13.3）、生成する VBA はランタイム `RAS_Rebase1` で 0 始まりに直す。`typeof` は `"Variant()"`。
* **既存のコード:** `const ws: Excel.Worksheet = activeSheet;` や `activeSheet.cells(1, 1)` はそのままコンパイルでき、警告（`W0306` / `W0305`）が出る。
* **ユニオン型にしていないもの:** 値が引数や状況でさまざまに変わるもの（`selection`、`application.inputBox`・`evaluate`・`run`・`caller`、`Range.value` など）、`Null` を返しうるもの、引数の有無で単体とコレクションが変わるもの（`chartObjects(...)` など）は `object` / `any` のまま。セルのエラー値を返しうるもの（`Range.value` など）は `cellValue`（§2.6.6）。
* **クラスが 1 つに決まっているもの:** タイプ ライブラリでは Object を返すが、返るオブジェクトのクラスが 1 つに決まっているもの（`ChartObjects.item`・`OLEObjects.item`・`FormatConditions.add`）は、そのクラス（`Excel.ChartObject` など）にしている。

```typescript
const f = application.getOpenFilename("Excel ブック,*.xlsx", 1, "開くブック", "開く", true);
if (typeof f == "Boolean") return;          // キャンセル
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

#### 2.6.6 セルの値（`cellValue`）

セルの値は、数値・文字列などのほかに、セルのエラー値（`#N/A`、`#DIV/0!` など。VBA の `Variant` の `vbError`）のことがある。VBA はエラー値を比較・演算・型変換すると、エラー値のときだけ実行時エラー 13（型が一致しません）になるため、テストで見つけにくい。そうした値を型 `cellValue` で表し、確かめずに使う箇所を警告する。

* **型:** `cellValue` は「エラー値のことがある `any`」。格納先は `any` と同じ `Variant`、`typeof` も同じ。どんな値も代入できる（`ws.range("A1").value = 1`）。
* **`cellValue` の値:** 同梱の型定義では `Range.value` / `value2`、`evaluate`（`` fx`…` ``、`Application` / `Worksheet` の `evaluate`）、`Application` の `match` / `index` / `vLookup`、`cvErr`。`toArray()` / `usedTable()` は `cellValue[][]`、`toColumn()` / `toRow()` は `cellValue[]`。`cellValue` の添字・`for...of` の要素も `cellValue`（複数セルの `value` は 2 次元配列）。型注釈のない変数・関数の戻り値は、ほかの型と同じく `cellValue` と推論される。自分の関数・フィールド・引数にも `cellValue` を書ける。
* **警告（`W0313`）:** `cellValue` の値を次のように使うと警告。比較（`==` / `!=` / `<` など）・演算（`+` / `-` / `!` / `++` など）・条件（`if` / `while` / `&&` / 三項演算子）・`switch`・添字・`as` による変換（`as any` を除く）・`cellValue` 以外の型の変数・引数・戻り値・フィールドへの代入（`any` も含む。`any` に入れると以降は警告されなくなるため）。テストファイルでは警告しない。
* **警告しない使い方:** `== null` / `!= null`（`IsEmpty` / `IsNull` になる）、`??`（エラー値は `null` ではないので結果も `cellValue`）、`typeof`、テンプレートリテラル（`CStr` と同じく `Error 2042` になる）、メンバーの参照、`cellValue` の変数・引数・フィールドへの代入、`as any`（そのまま使うことを明示する）。同梱の型定義でエラー値を受け取る引数は `cellValue` にしている（`isError`・`isNumeric`・`isDate`・`isEmpty`・`isNull`・`isObject`・`isArray`・`typeName`・`varType`、`debug.print`、`Application` の `match` / `vLookup` の検索値、`WorksheetFunction` の `isError` / `isNA` / `isErr` / `ifError` / `ifNa` などの判定関数）。`console.log` も受け取る。
* **絞り込み（§2.6.4 と同じ範囲）:** ローカル変数・引数の `cellValue` は、`isError(v)`（VBA の `IsError`・`WorksheetFunction.IsError`）が偽の側、`isNumeric(v)` / `isDate(v)` / `isEmpty(v)` / `isNull(v)` / `isObject(v)` / `isArray(v)` が真の側、`typeof v == "Error"` が偽の側で `any` になる。`typeof v == "String"` などほかの型名なら、真の側でその型になる。`if (isError(v)) continue;` のように抜けた後も同じ。その範囲で変数に代入すると絞り込みは成り立たない。
* **変換:** `Excel.errorToNull(v)` はエラー値を `null` にして、型の `cellValue` を `any` にする（`cellValue[][]` は `any[][]`。§13.3）。既定値は `??` で付ける（`Excel.errorToNull(v) ?? 0`）。
* **警告（`W0315`）:** セルには人が入力した文字列（数量の列の「十二」、日付の列の「未定」など）も入る。VBA の `CInt` / `CLng` / `CLngLng` / `CLngPtr` / `CByte` / `CSng` / `CDbl` / `CCur` / `CDec` は数値にできない文字列で、`CDate` は日付にできない文字列で実行時エラー 13 になるため、セルの値を確かめずに変換する箇所を警告する。対象は、引数が `cellValue` の値か、`cellValue` の値（またはそれを渡した関数の `any` / `string` の戻り値。`Excel.errorToNull(…)`・`trim(…)` など）で初期化したローカル変数のとき（`isError()` で `any` に絞り込んだ後も対象）。同じ関数の中で、同じ式を `isNumeric(…)`（`cDate` は `isDate(…)`）か `typeof` で確かめていれば警告しない。明示の変換のほか、同じ値を数値の型（`byte`・`short`・`int`・`long`・`float`・`double`・`currency`・`decimal`）・`date` の変数（型注釈のある宣言、代入）・自分の関数の引数に入れる暗黙の変換（`const n: int = v`。VBA は `CInt` と同じく変換し、同じく実行時エラー 13 になる）も警告する。同じ引数の `W0313` は出さない（`W0315` が兼ねる）。テストファイルでは警告しない。

```typescript
const v = ws.range("A1").value;          // v: cellValue
if (v == "済") { ... }                    // 警告 W0313（#N/A なら実行時エラー）
if (isError(v)) return;
if (v == "済") { ... }                    // v: any。警告なし
const n = cLng(v);                       // 警告 W0315（「十二」なら実行時エラー）
const m: int = v;                        // 警告 W0315（暗黙の変換も同じ）
if (isNumeric(v)) total += cLng(v);      // 警告なし

const rows = Excel.errorToNull(ws.range("A1:C9").toArray());   // any[][]
const price = Excel.errorToNull(ws.cells(r, 3).value) ?? 0;

function lookup(code: string) {          // 戻り値は cellValue と推論される
    return application.vLookup(code, Sheet2.range("A:C"), 3, false);
}
```

### 2.7 Excel の数式（`` fx`…` ``）

VBA の `[A1]`・`[SUM(A1:A10)]`（`Evaluate` の省略形）に当たる書き方として、タグ `fx` を付けたテンプレートリテラルを使う。`[…]` は配列リテラルと区別できないため使わない。

```typescript
const total = fx`SUM(A1:A10)`;                      // Evaluate("SUM(A1:A10)")
const price = ws.fx`VLOOKUP(${code}, 'Price list'!A:C, 3, FALSE)`;
                                                    // ws.Evaluate("VLOOKUP(" & code & ", 'Price list'!A:C, 3, FALSE)")
ws.range("B1").value = fx`TODAY()`;
```

* **意味:** `` fx`数式` `` は `evaluate("数式")`、`` obj.fx`数式` `` は `obj.evaluate("数式")` と同じ。値の型は `any`。修飾しない `fx` は、修飾しない `evaluate` と同じく VBA の `Evaluate(…)` になる（VBA の `[…]` と同じく、標準モジュールでは `Application.Evaluate`、シートのモジュールではそのシートの `Evaluate`）。
* **`${…}`:** 普通のテンプレートリテラルと同じく、RAS の式の値を文字列にして埋め込む（`&` の連結になる）。`${…}` が無ければ文字列リテラルとして出力する。数式の中の `"` は VBA の文字列では `""` に直す。
* **タグ:** タグに書けるのは `fx` だけで、それ以外のタグ付きテンプレートはエラー。`fx` とテンプレートの間に改行は置けない（改行があると別の式になる）。
* **VBA からの変換（§14.7.1）:** 式の中の `[A1]`・`[$B$2]`・`[Sheet1!A1:B2]`・`[SUM(A1:A3)]` は `` fx`…` `` にする。識別子だけの `[name]`（`[_Default]` など、括弧で囲んだ名前）は名前のまま。
* **エディタ（§16.2）:** 数式の中は Excel の数式として色分けする（関数・セル参照・シート名・文字列・数値・エラー値・`TRUE` / `FALSE`・演算子。`${…}` の中は RAS）。補完は Excel のワークシート関数（Excel 互換レイヤーの計算エンジンにある約 520 個。`NAME(` を挿入する）を表示し、関数の `(` の中ではパラメーター情報、関数名のホバーではシグネチャと説明を表示する。数式の文字列・セル参照の中では何も表示しない。関数の一覧（`crates/ras-compiler/stdlib/formula_functions.json`）は互換レイヤーのエンジンから作り、自動テストで一致を確かめる。

### 2.8 正規表現リテラル（`/…/`）

`/パターン/フラグ` と書くと、そのパターンとフラグを設定した `VBScript.RegExp`（§15.3）になる。

```typescript
const re = /(\d{4})\/(\d{1,2})/g;          // Set re = RAS_SharedRegExp("(\d{4})\/(\d{1,2})", "g")
if (/^abc/i.test(s)) return;               // If RAS_SharedRegExp("^abc", "i").Test(s) Then
for (const m of /[A-Z]+/g.execute(s)) n += m.length;
const guide = /^ｶﾞｲﾄﾞ\d+$/w;               // RAS_SharedRegExp("^(?:ガ|ｶﾞ)[ｲイ](?:ド|ﾄﾞ)[0-9０-９]+$")
const own = /abc/;                         // Set own = RAS_RegExp("abc")
own.ignoreCase = true;
```

* **意味:** `new VBScript.RegExp()` で作って `pattern` とフラグのプロパティを設定したものと同じ。型は `VBScript.RegExp`。VBA にはランタイム `RAS_RegExp(パターン, フラグ)` の呼び出しを出力する（`CreateObject("VBScript.RegExp")` で作る。参照設定は不要）。
* **オブジェクトの使い回し:** 照合にしか使わないリテラルは、オブジェクトを 1 つだけ作って使い回す（`RAS_SharedRegExp`。パターンとフラグごとに 1 つを、最初に使うときに作る）。ループや何度も呼ぶ関数の中に書いても、`CreateObject` とパターンの解析は 1 回で済む。対象は、リテラルに直接 `test` / `execute` / `replace` を呼ぶもの（`/^abc/i.test(s)`）と、関数の中の `const` に入れて、その変数を `test` / `execute` / `replace` の呼び出しにしか使わないもの。それ以外（プロパティを書き換える、引数に渡す、`let` やフィールドに入れる、関数から返すなど）は、プログラムがオブジェクトを書き換えたり持ち続けたりできるので、評価するたびに新しいオブジェクトを作る（`RAS_RegExp`）。
* **フラグ:** `g`（`global`: 一致するものをすべて探す）、`i`（`ignoreCase`: 大文字と小文字を区別しない）、`m`（`multiline`: `^` と `$` を各行の先頭と末尾にも一致させる）、`w`（半角と全角を区別しない）。組み合わせられる（`/abc/giw`）。ほかの文字と、同じフラグの重複はエラー。
* **パターン:** `/` と `/` の間に書いた文字を、そのまま `pattern` に渡す。文字列リテラルと違い `\` を重ねて書かない（`\d`）。パターンの中の `/` は `\/` と書く（`[…]` の中ではそのまま書ける）。構文は `VBScript.RegExp` のもの（後読み `(?<=…)`・`(?<!…)`、名前付きグループ `(?<名前>…)` と `\k<名前>`、Unicode のプロパティ `\p{…}`、`(?:` `(?=` `(?!` 以外の `(?…` は使えず、コンパイル エラーになる。VBA では実行時エラー 5017 になり、デバッグ実行の JavaScript では動いてしまうため）。リテラルは 1 行に書く。
* **`/` の読み方:** 式が始まる位置の `/`（文の先頭、演算子・`(`・`[`・`,`・`=`・`:`・`return` などの後、`for (const m of` の後）が正規表現リテラルを始める。値の後の `/`（名前・リテラル・`)`・`]`・`}` の後）は除算。同じ行に閉じる `/` が無いときも除算として読む。`}` の直後に正規表現リテラルで文を始めるときは、括弧で囲む。
* **半角と全角を区別しない（`w`）:** `VBScript.RegExp` にこの機能は無いので、コンパイル時にパターンを書き換えて、文字がもう一方の幅の文字にも一致するようにする。フラグとしてはオブジェクトに残らない（後から `pattern` を代入したパターンには効かない）。
  * **対象の文字:** 英数字と記号（`!`〜`~` と `！`〜`～`）、空白（半角の空白と全角の空白）、`¥` と `￥`、カタカナと句読点（`ｱ` と `ア`、`｡｢｣､･ｰ` と `。「」、・ー`）。濁点・半濁点の付いたカタカナは、半角の 2 文字と全角の 1 文字が一致する（`ｶﾞ` と `ガ`）。ひらがな・漢字はそのまま。
  * **文字:** `a` は `[aａ]`、`ガ`・`ｶﾞ` は `(?:ガ|ｶﾞ)` になる。濁点・半濁点が付きうるカタカナは、半角の文字の後に濁点が続かないことも確かめる（`カ` は `(?:カ|ｶ(?!ﾞ))`。`ｶﾞ` は `ガ` であって `カ` ではない）。`\.` のように `\` を付けた記号と、全角で書いた記号（`．`）も同じ（`[.．]`）。
  * **`\d`・`\w`・`\s`:** 全角の数字（`[0-9０-９]`）、全角の英数字と `＿`、全角の空白にも一致する。`\D`・`\W`・`\S` はその否定。
  * **文字クラス `[…]`:** それぞれの文字と範囲に、もう一方の幅を加える（`[a-z]` は `[a-zａ-ｚ]`、`[^0-9]` は `[^0-9０-９]`、`[ア-ン]` は半角カタカナを 1 文字ずつ加える）。濁点・半濁点が関わるカタカナを含む文字クラスは、`ｶﾞ` を 1 文字として扱えるように選択に書き換える（`[ガ]` は `(?:ｶﾞ|[ガ])`、`[カ]` は `(?:ｶ(?!ﾞ)|[カ])`、`[^ガ]` は「`ガ`・`ｶﾞ` 以外の 1 文字（`ｶﾞ` のような 2 文字の組は 1 文字と数える）」）。`VBScript.RegExp` には後読みが無いので、否定の文字クラス `[^…]` をこの形に書き換えたときは、半角の濁点・半濁点（`ﾞ`・`ﾟ`）だけには一致しない（`ｶﾞ` の濁点だけに一致しないようにするため。カタカナに続かない単独の `ﾞ` にも一致しなくなる）。また、パターンに書いた `ﾞ`・`ﾟ` そのもの（`/ﾞ/w`）は、`ｶﾞ` の濁点にも一致する。文字クラスの中の `\D`・`\W`・`\S` は書き換えない。
  * **そのままのもの:** `\x41`・`\u0041` のようにコードで書いた文字、後方参照（`\1`）、`\b`、量指定子（`{2,3}`）、`(?:`・`(?=`・`(?!`。
  * **`i` との組み合わせ:** 大文字と小文字の区別は `i` でなくす。`w` と一緒に書くと、英字はもう一方の大文字・小文字の全角の文字も加える（`/abc/iw` の `a` は `[aａＡ]` になり、`ＡＢＣ` にも一致する）。
* **デバッグ実行:** `new VBScript.RegExp()` と同じオブジェクトを作る（§14.10.5）。
* **エディタ（§16.2）:** パターンを正規表現として色分けする。

---

## 3. 関数定義と引数（ByVal / ByRef）

VBAのデフォルトが `ByRef` であることに起因する事故を防ぐため、RASでは**デフォルトを `ByVal`** とし、参照渡しを明示する。

* **構文:** 引数名の前に `byref`（または `byval`）修飾子を記述可能。省略時は `ByVal`。
* **`byref` に渡すもの:** 変数（フィールド・配列の要素を含む）を渡す。リテラルや式は渡せない（`E0406`）。例外として、型が `any` の `byref` 引数（VBA の `ByRef … As Variant`）には式も渡せる（VBA と同じく一時的な値が渡り、書き換えは捨てられる）。VBA のコードが大きな配列をコピーせずに関数へ渡すときの形であり、取り込み（§14.7.1）は `ByVal` の付いていない `Variant`・配列の引数を `byref` のままにする。
* **可視性:** `export function` → `Public`、`export` なし → `Private`。
* **戻り値:** `return expr;` は `関数名 = expr` ＋ `Exit Function` に変換する（末尾の `return` では `Exit` を省略）。オブジェクト型の戻り値は `Set 関数名 = expr`。
* **`void` 関数:** `Sub` として出力する。
* **可変長引数:** 最後の引数を `...rest: any[]` と書くと、余分な引数を配列で受け取る（VBA の `ParamArray`。§3.5）。

### 3.1 コード変換例

**RASコード:**
```typescript
function calculate(x: double, byref outResult: double): boolean {
    outResult = x * 2;
    return true;
}
```

**出力VBAコード:**
```vba
Private Function calculate(ByVal x As Double, ByRef outResult As Double) As Boolean
    outResult = x * 2&
    calculate = True
End Function
```

### 3.2 拡張メソッド

C# の拡張メソッドと同様に、既存の型（プリミティブ型・配列・Excel 等の COM 型・RAS のクラス）にメソッドを後付けし、`x.method()` の形で呼べるようにする。

#### 3.2.1 構文

TypeScript の `this` パラメータ構文を流用する。第1引数を `this: 型` と書いた関数が拡張メソッドになる（TS 由来のエディタ資産でそのままハイライトされる）。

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

* 本体中の `this` は受け取ったオブジェクト（レシーバ）を指す。
* `byref this: T` と書くと、レシーバを参照渡しにできる（例: `function inc(byref this: int) { this++; }` → `counter.inc()`）。この場合レシーバは左辺値でなければならず、リテラルや式を渡すとエラー（§6 ルール5と同じ）。
* ジェネリクス: `function first<T>(this: T[]): T` のように型パラメータを使える（§2.4）。

#### 3.2.2 呼び出し側

```typescript
import { isBlank, padLeft } from "src/strutil";
import * as xl from "src/excelutil";   // 名前空間インポートでもモジュール内の拡張メソッドがすべて有効になる

if (!name.isBlank()) {
    code = id.padLeft(6, "0");
}
const last = Sheet1.lastRow();
```

**出力VBAコード:**
```vba
    If Not StrUtil.isBlank(name) Then
        code = StrUtil.padLeft(id, 6&, "0")
    End If
    last = ExcelUtil.lastRow(Sheet1, 1&)
```

* 拡張メソッドの呼び出しは、定義モジュールで修飾した通常の関数呼び出し（レシーバを第1引数）に変換する。実行時コストは通常の関数呼び出しと同じで、§8 のインライン展開・ループ内自動展開の対象にもなる（`inline function f(this: T)` も可）。
* レシーバ式は他の引数より先に、1回だけ評価する。

#### 3.2.3 解決規則

1. **型のメンバが優先:** レシーバの型（COM 型ライブラリ・RAS クラス）に同名のメソッド/プロパティがあれば、そちらを呼ぶ（C# と同じ）。拡張メソッド側には「型のメンバに隠されて呼ばれない」警告を出す。
2. **スコープ:** 同じモジュールで定義された拡張メソッドと、`import` したモジュールの `export` された拡張メソッドが候補になる。
3. **適合性:** レシーバの静的型が `this` の型と一致、または暗黙変換（§2.3 の拡大変換、配列要素型の一致、クラスの継承・インターフェイス実装）で適合するもの。
4. **最も具体的な候補を選ぶ:** 複数の候補が適合する場合、変換が少ないものを選ぶ。決まらない場合は曖昧エラー。
5. **`any` / `object` 型のレシーバ:** 静的型が不明なため拡張メソッドは解決しない（遅延バインディングのメンバ呼び出しになる）。同名の拡張メソッドがスコープにある場合は「拡張メソッドは使われない」警告を出す。`any` / `cellValue` 型のレシーバに文字列のメソッド（`trim`・`includes`・`split` など。`toString` を除く）を書いた場合も、文字列のメソッドではなく値のメンバーの呼び出しになり、値が文字列なら実行時エラー 424 になるため、警告（`W0307`）を出す（`(strConv(s, vbNarrow) as string).trim()` と型を付ける）。
6. **`null` レシーバ:** オブジェクト型のレシーバが `Nothing` でも呼び出しは行われる（C# と同じ）。拡張メソッド内で `this == null` を判定できる。

#### 3.2.4 標準ライブラリ

* `map` / `filter` / `forEach` / `reduce` 等の配列メソッド、文字列メソッド（`trim`, `padLeft`, `startsWith` 等）、Range 用の `toArray` / `fromArray`（§9.4）は、標準ライブラリの拡張メソッドとして定義する。ユーザー定義の拡張メソッドと同じ仕組みで解決され、§4 のループ融合はこれらに対するコンパイラ組み込みの最適化として行う。
* 標準ライブラリの拡張メソッドは暗黙にインポートされる。ユーザー定義の同名・同シグネチャの拡張メソッドがスコープにある場合はユーザー定義が優先する（警告を出す）。
* **RAS標準ライブラリ（RAS で書いたもの）:** Range・シート・ブック（§9.5）と文字列・配列（§15.4.1、§15.4.2）の拡張メソッドは、コンパイラに同梱した RAS のモジュール（`crates/ras-compiler/stdlib/ras_range.ras` などの `ras_range` / `ras_sheet` / `ras_book` / `ras_text` / `ras_array`）に書いてある。`export` された拡張メソッドは、どのモジュールでもインポートなしで使える。
  * **優先順位:** 型のメンバー（Excel の `Range.Find` など）が最も優先で、次にモジュール自身とインポートした拡張メソッド、最後に RAS標準ライブラリの拡張メソッド。プロジェクトが同じ名前の拡張メソッド（`lastRow(this: Excel.Worksheet)` など）を持っていれば、警告なしにそちらを呼ぶ。
  * **出力:** 使った関数（とそれが呼ぶ関数）だけを、ライブラリごとのモジュール（`RAS_Range`・`RAS_Sheet`・`RAS_Book`・`RAS_Text`・`RAS_Array`。`Option Private Module`）に出力する。VBA の手続き名は `RAS_` の後に名前の先頭を大文字にしたもの（`ws.findAll(…)` → `RAS_Sheet.RAS_FindAll(ws, …)`）。Excel のメンバーと同じ綴りの手続き（`Find`）を作って、VBE がプロジェクト全体の `.Find` の大文字小文字を書き換えることがないようにするため。`path` / `fs` / `csv` / `json` / `xml`（§15.4.3〜§15.4.7）は `import` して使う RAS標準ライブラリで、`RAS_Path`・`RAS_Fs`・`RAS_Csv`・`RAS_Json`・`RAS_Xml` に出力する。2 つのライブラリにある同じ名前の関数を区別するため、`csv` / `json` / `xml` の手続き名にはライブラリの名前を挟む（`csv.parse` → `RAS_Csv.RAS_CsvParse`、`json.parse` → `RAS_Json.RAS_JsonParse`）。`xml` の `XmlNode` はクラス モジュール `XmlNode` になる。
  * **デバッグ実行（§14.10）:** 同じ RAS のコードを JavaScript に変換して実行する。Excel のないデバッグ実行では、Excel 互換レイヤーのメンバー（§14.10.8）で動く。

### 3.3 名前付き引数

引数を `引数名: 値` の形で渡せる。省略可能な引数（既定値付き・`?` 付き）の途中を飛ばして、後ろの引数だけを指定するときに使う。

* **構文:** 引数リストの中に `name: expr` と書く。名前のない引数（位置引数）と混ぜられるが、名前付き引数の後ろに位置引数は書けない（`f(1, c: "z")` は可、`f(a: 1, 2)` は不可）。名前付き引数どうしの順序は自由。
* **使える呼び出し:** 宣言のある関数・メソッド・コンストラクタ（`new`）・拡張メソッド・Excel / VBA のメンバーとグローバル関数（`.d.ras` の引数名）・既定メンバー。引数名は宣言どおりに書く（大文字小文字を区別する。Excel / VBA の引数名も camelCase: `lookAt`、`matchCase`）。
* **遅延バインディング:** `any` / `object` 型の値のメンバーの呼び出し（`sheet.select(replace: false)`）にも書ける。宣言がないため並べ替えはせず、VBA の名前付き引数（`sheet.select replace:=False`）として出力し、引数は実行時に VBA が名前で探す（名前が違えば実行時エラー 448。Excel のオブジェクトでは Excel のエラー 1004）。名前付き引数の後ろに位置引数は書かない。JavaScript での実行（`ras run` / `ras test` の互換レイヤー、Excel を COM で操作するデバッグ実行）でも同じく、呼び出し先の引数を名前で探す（互換レイヤーと RAS のクラスでは関数の引数名で、COM のオブジェクトでは `IDispatch` の名前付き引数で。名前が違えば同じエラー）。
* **使えない呼び出し:** 関数型の値（ラムダ）・配列や文字列などの組み込みメソッド・`new Error` / `new Map` / `new Array`。
* **拡張メソッド:** `this` 引数はレシーバで渡すため、名前では指定できない。
* **変換:** コンパイル時に宣言の順序に並べ替え、指定されなかった引数は `undefined`（§3.4 の引数の省略と同じ）として扱う。RAS の関数では既定値を埋め込み、Excel / VBA のメンバーでは引数を空欄にする（VBA の `,,`）。
* **評価順:** 引数の式は、書いた順ではなく宣言の順に評価される。副作用のある式を複数渡すときは注意する。
* **エラー:** 存在しない引数名（E0412。大文字小文字だけが違う場合は正しい名前を示す）、同じ引数の二重指定・名前付き引数の後ろの位置引数（E0413）、必須の引数の指定漏れ（E0414）、名前付き引数を使えない呼び出し（E0411）。`...` の可変長引数は名前で指定できない（E0412）。

**RASコード:**
```typescript
function label(a: int, b: int = 2, c: string = "x"): string { ... }

export function demo(ws: Excel.Worksheet) {
    const s = label(a: 123, c: "あいう");
    const r = ws.range("A:A").find("x", lookAt: xlWhole, matchCase: true);
    msgBox("完了しました", title: "集計");
}
```

**出力VBAコード:**
```vba
s = label(123&, 2&, "あいう")
Set r = ws.Range("A:A").Find("x",,, xlWhole,,, True)
MsgBox "完了しました",, "集計"
```

### 3.4 引数の省略（`undefined`）

位置で渡す引数リストの途中に `undefined` を書くと、その省略可能な引数を指定しなかったことになる（`label(1, undefined, "z")`）。扱いは名前付き引数で飛ばした引数と同じ。

**省略された引数をそのまま渡す:** 型が `any` の省略可能な引数（`tip?: any`。既定値なし）を、Excel / VBA のメンバーや遅延バインディングの呼び出しの引数にそのまま書くと、省略されていたとき（値が `Empty`）は、渡した先でも省略したことになる（`sheet.hyperlinks.add(cell, "", screenTip: tip)`）。`Empty` を値として受け取れないメンバーに、省略可能な引数を中継できる。出力は `RAS_Opt(tip)`。RAS の関数に渡すときは、ふつうの値（`Empty`）として渡る。

### 3.5 可変長引数（`...rest: any[]`）

最後の引数を `...名前: any[]` と宣言すると、その位置から後ろに渡された引数を、いくつでも配列として受け取れる（VBA の `ParamArray`）。

* **宣言:** 関数（拡張メソッドを含む）・クラスのメソッド・コンストラクタ（フォームの `constructor` を含む）の**最後の引数**にだけ書ける。型は `any[]`。`byref`・`?`・既定値は付けられない。アロー関数・インターフェイスのメンバー・プロパティ（`get` / `set`）・`declare` の関数には書けない（どれも `E0152`）。
* **関数の中:** 通常の 0 始まりの `any[]` として使う（`rest.length`、`for...of`、添字、`push`、ほかの関数に渡す）。余分な引数が 1 つも渡されなければ空の配列（`length == 0`）。呼び出し元の変数の写しなので、要素を書き換えても呼び出し元には影響しない。
* **呼び出し:** 余分な引数はいくつでも渡せ、それぞれ `any` として渡る（`null` は `Empty`）。配列を渡すと、配列 1 つが 1 つの要素になる（展開はしない。呼び出し側のスプレッド `f(...xs)` は無い）。名前付き引数（§3.3）では指定できない（`E0412`）。必須の引数が足りなければ `E0402`（「1 個以上必要」）。
* **出力:** 最後の引数を `ParamArray 名前() As Variant` にする。VBA は `ParamArray` をほかのプロシージャへ参照渡しできず（「ParamArray の使い方が不正です」）、RAS の配列操作はランタイムに配列を参照渡しするため、プロシージャの先頭で通常の変数（`ras_名前`。`any[]` は `Variant`）に写し、本体はそれを使う。VBA では `ParamArray` と `Optional` を併用できないので、可変長引数のある関数の引数は `Optional` にしない（RAS からの呼び出しは既定値を埋めて渡す。§3.3）。コンストラクタでは、ファクトリ関数（`New_Foo`）が `ParamArray` で受け取り、写した配列を `RAS_Init` に渡す。
* **インライン展開:** 可変長引数のある関数は展開しない（§8）。
* **デバッグ実行（§14.10）:** JavaScript の残余引数（`...rest`）にする。

**RASコード:**
```typescript
export function joinPath(first: string, ...rest: any[]): string {
    if (rest.length == 0) return first;
    return first + "\\" + rest.join("\\");
}

export function demo(): string {
    return joinPath("C:", "work", 2026);
}
```

**出力VBAコード:**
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

### 3.6 アクセサー（プロパティ: `get` / `set`）

`get 名前(): T { ... }`（getter）と `set 名前(value: T) { ... }`（setter）で、プロパティを宣言する。VBA の `Property Get` / `Property Let` / `Property Set` プロシージャになる。手書きの VBA にある `Property` プロシージャを、公開している名前と形を変えずに RAS で書くためのものである。書ける場所は 2 つ。

* **クラスの中:** そのクラスのインスタンス（`static` を付ければクラス）のプロパティ。`private` / `protected` も付けられる。
* **ファイルのトップレベル:** そのモジュールのプロパティ（§3.6.1）。`export` を付けると `Public`、付けなければ `Private`。

規則は共通である。

* **getter:** 値を返す。戻り値の型注釈を省くと、関数と同じく本体から推論する。
* **setter:** 代入された値を**最後の引数**で受け取る（省略可能にはできない）。戻り値の型は書けない。値の型がオブジェクト型（クラス・`object`・Excel のオブジェクトなど）なら `Property Set` を、それ以外なら `Property Let` を出力し、代入する側も `Set` を付ける・付けないを合わせる。値の型が `any`（`cellValue`・値とオブジェクトのユニオン型）のときは、代入する値によって `Let` と `Set` のどちらにもなる（§2.3）ので、同じ本体の `Property Let` と `Property Set` の両方を出力する。
* **読み取り専用・書き込み専用:** getter だけのプロパティには代入できない（`E0323`）。setter だけのプロパティは読み取れない（`E0326`。`+=`・`++` も読み取るので使えない）。
* **getter と setter の一致:** getter の型と setter の値の型は同じにする。引数のあるプロパティ（§3.6.2）では、setter の引数は、getter の引数の後ろに値の引数を 1 つ足したものにする（数・型・省略できるかどうかを揃える。引数の名前は違ってよい）。VBA は食い違う `Property Get` / `Let` をコンパイルできないので、RAS がエラーにする（`E0155`）。
* **書けないもの:** 型パラメーター、`byref` の引数、拡張メソッドの `this` 引数、`@macro`・`@on`・`@init`・`@udf`・`@ribbon`（`E0155`）。アクセサーはインライン展開しない（§8）。型定義（`.d.ras`）には書けない（プロパティは `name: T`、引数のあるプロパティは `name(index: K): T` と書く。§15.3）。
* **ドキュメントコメント:** getter と setter の両方に書けるが、VBA のプロパティの説明（`VB_Description`）は 1 つなので、getter のもの（getter が無ければ setter のもの）を出力する。

#### 3.6.1 モジュールのプロパティ

ファイルのトップレベルに書いたアクセサーは、そのファイルのモジュールのプロパティになる。同じ名前の getter と setter を 1 つずつ書ける（同じ名前の関数・変数とは同時に宣言できない。`E0101`）。

* **`src/` のファイル（標準モジュール）:** ファイルの中では変数と同じように読み書きする（`total`、`total = 3`、`total += 1`）。ほかのファイルからは、`export` したものを `import { total } from "src/settings"` で取り込むか、モジュール名を付けて参照する（`Settings.total`。§12.1.2）。getter だけを `export` すれば、ほかのファイルからは読み取り専用になる。
* **シート・`ThisWorkbook` のファイル（`objects/<コード名>.ras`。§12.2）とフォームのコードビハインド（`forms/<名前>.ras`。§14.11.2）:** そのシート・ブック・フォームのプロパティになる。規則は、これらのファイルの関数と同じである: ファイルの中では名前だけで（`count`）、`export` したものは `this.count` でも参照できる。ほかのファイルからは、`export` したものをシートのコード名・フォームの名前・フォームのインスタンスを通して参照する（`Sheet1.count`、`Sheet1.count = 3`、`frmInput.count`、`new frmInput().count`）。フォームのインスタンスは、それぞれが自分の値を持つ。
* **名前:** 関数と同じく、VBA の関数と同じ名前のプロパティは、生成する VBA では末尾に `_` を付ける（§13.6）。シート・ブックのメンバー、シートの上のコントロールと同じ名前は付けられない（`E0651`）。
* **マクロ・テストの生成:** アクセサーは、引数が無くてもマクロの一覧（§12.4）にもデバッグ実行の入口（§14.10）にも入らない。「テストを生成」（§14.12.10）の対象にもならない。

#### 3.6.2 引数のあるプロパティ

getter・setter は引数を取れる（クラスのものもモジュールのものも）。VBA の引数付きの `Property` プロシージャ（`Property Get Item(ByVal key As String) As Variant`）に当たる。

* **読み取り:** 関数と同じく呼び出す（`obj.item("k")`、`item("k")`、`Sheet1.item("k")`）。引数を書かずに `obj.item` とは書けない（`E0382`）。
* **代入:** 呼び出しの形に代入する（`obj.item("k") = v`）。`+=` などの複合代入と `++` / `--` も使える（getter で読み、setter で書く。レシーバと引数の式は 1 回だけ評価する）。引数は setter の引数（値を除く）と、値は setter の最後の引数の型と照合する。
* **省略可能な引数:** 関数と同じく `key?: string`・既定値を書ける。VBA では `Optional` になり、`Property Let` では値の引数の前に置かれる。RAS からの呼び出しでは、省略した引数に既定値を埋め込む（§3.3 と同じ）。名前付き引数も使える。
* **呼び出しの形への代入ができるもの:** ここで宣言したプロパティと、§3.6.3 のもの。関数・メソッドの戻り値には代入できない（`E0325`）。`Scripting.Dictionary` / `Map` の `d[key] = value` は従来どおり使える。

**RASコード:**
```typescript
// src/settings.ras
let cache: int;
let names: string[] = ["", "", ""];

/** 合計。 */
export get total(): int {
    return cache;
}
export set total(v: int) {
    cache = v;
}

// 引数のあるプロパティ: setter の最後の引数が、代入された値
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
    ws.cells(1, 2) = total;      // §3.6.3: セル範囲の value への代入
    o.prop(1) = label(0);        // §3.6.3: 遅延バインディング
}

// src/main.ras
export function run() {
    Settings.total = Settings.total + 1;
    Settings.label(2) = "z";
}
```

**出力VBAコード:**
```vba
' Settings.bas
' 合計。
Public Property Get total() As Long
Attribute total.VB_Description = "合計。"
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

#### 3.6.3 Excel / VBA のオブジェクトと遅延バインディングの、引数のあるプロパティへの代入

VBA では `ListBox1.Selected(i) = True`・`ws.Cells(1, 2) = x`・`obj.Prop(i) = v` のように、引数のあるプロパティに代入できる。RAS でも同じ形で書ける。

* **`object` / `any` のメンバー（遅延バインディング）:** `o.prop(i) = v`、既定メンバーの `o(i) = v` を書ける。プロパティは VBA が実行時に探す。値は何でも代入でき、`Set` を付けるかどうかは、ほかの代入と同じく値の型で決まる（値が `any` なら実行時に決める。§2.3）。
* **型定義のあるホストのメンバー:** 同梱の型定義（`.d.ras`）は、引数のあるプロパティとメソッドをどちらも `Name(args): T` と書くので、構文からは区別できない。代入できるのは、ドキュメントコメントに `@property` と記したメンバーだけである（§16.1.2）。記していないメンバーの呼び出しへの代入は `E0325`（メソッドの戻り値への代入を見逃さないため）。同梱の型定義では次のものに付けてある。
  * MSForms: `ListBox` / `ComboBox` の `list(index, column)`・`column(column, index)`、`ListBox` の `selected(index)`。型はそのプロパティの型（`selected` は `boolean`、`list` は `any`）で照合する。引数をすべて省略した形にも代入できる（`this.lstItems.list = rows`）。
  * `Scripting.Dictionary`: `d.item(key) = v` と既定メンバーの `d(key) = v`（`d[key] = v` と同じ）。
  * Excel: セル範囲を返す `range(...)`・`cells(...)`・`rows(...)`・`columns(...)`（`Application`・`Worksheet`・`Range` のものと、修飾しないグローバル）、`Range` の `item(...)`・`offset(...)`・`resize(...)` と既定メンバー（`rng(1, 2)`）。行・列の番号で書く `ws.range(上, 左, 下, 右)`（§9.4.2）も同じ。
* **セル範囲を返すプロパティへの代入:** `ws.cells(1, 2) = v` は、VBA と同じく、返ってきたセル範囲の既定メンバー（`Value`）への代入である（`ws.cells(1, 2).value = v` と同じ結果）。値は `value` の型（`cellValue`）で照合し、VBA には `ws.Cells(1, 2) = v` をそのまま、常に `Set` なしで出力する。オブジェクト型の値は代入できない（`E0325`。VBA では `Set` が要るが、このプロパティには `Set` できない）。`+=` と `++` も使える（`ws.cells(1, 2) += 1`）。セルの値の一括転送（§9）は `.value` と書いた読み書きだけを対象にするので、ループの中では `.value` を書くほうがよい。
* セル範囲以外のオブジェクトを返すプロパティ（`workbooks.item(1)` など）の呼び出しには代入できない（代入するメンバーを書く）。
* **プロジェクトの型定義:** プロジェクトの `.d.ras` に書いたホストのメンバーも、ドキュメントコメントに `@property` を書けば同じように代入できる。

---

## 4. 無名関数（ラムダ式）と配列操作

無名関数の用途は配列・コレクションの操作（`map`, `filter`, `forEach`, `reduce`, `some`, `every`, `find`, `findIndex`, `sort` 等）に特化する。配列・文字列の一部の取り出し（範囲 `xs[1..^1]`）は §4.5。

* **構文:** アロー関数 `(x) => x * 2` または `(x: double) => { return x * 2; }`。
* **キャプチャ制約（重要）:**
  * 無名関数内で参照できる外部スコープの変数は**イミュータブル（`const` または読み取り専用変数）のみ**。
  * 無名関数内での外部変数の書き換えはコンパイルエラー。
  * 例外: `on` / `addEventListener` に渡すイベントハンドラ（§12.2.3）の中では、モジュール変数（フォーム・シートのファイルの変数を含む）を書き換えられる。イベントハンドラは状態を持つのが普通で、モジュール変数は生成時のコピーではなく変数そのものを参照するためである。外側の関数のローカル変数は、イベントハンドラでも書き換えられない。

* **`sort` / `indexOf` / `includes` の比べ方:**
  * `sort()` / `sort((a, b) => …)` は安定な並べ替え（JavaScript と同じく、等しい要素は元の順のまま）。ランタイム `RAS_Sort` / `RAS_SortBy` はマージ ソートで、比較関数が矛盾した結果を返しても（`() => -1`）配列の外を読まない。デバッグ実行も同じ手順で並べるので、そうした比較関数でも同じ順になる。
  * `indexOf(x, from)` / `includes(x, from)` は、要素をユニオン型の `==`（`RAS_UnionEq`、§2.6.2）で比べる。種類の違う値は等しくない（`null` は `0` や `""` と等しくない）。エラー値（`#N/A` など）があっても実行時エラーにならない。負の `from` は末尾から数える（JavaScript と同じ）。
* **`any[]` の空の配列:** `any[]` は `Variant` に入れる（§9.2.1）。`[]` と初期値のない宣言は空の配列（`Array()`）にする（`Empty` に `push` の `ReDim Preserve` をすると実行時エラー 13 になるため）。

### 4.1 トランスパイル仕様

ラムダ式は次の優先順位で変換する。

1. **ループ融合（既定）:** 配列メソッドの引数にラムダ式が**直接リテラルで**書かれている場合、クラスを生成せず、呼び出し元にループとして直接展開する。`arr.filter(...).map(...)` のようなチェーンは1本のループに融合する。
   * コールバックが受け取る添字は、JavaScript と同じく「そのメソッドを呼んだ配列の中での位置」である。融合しても変わらない。`filter` の後段（`arr.filter(f).map((x, i) => ...)` の `i`、`arr.filter(f).findIndex(g)` の結果）は、絞り込みを通った要素の中での位置になる。後段が添字を使うときだけ、`filter` ごとに通過した要素を数える。
2. **クロージャクラス（エスケープ時のみ）:** ラムダが変数に代入される・関数の引数として渡される・戻り値になる等、呼び出し位置で本体を特定できない場合のみ、従来通りクラスモジュール（`RAS_Lambda_001.cls`）を生成する。
   * キャプチャされた定数はパブリックフィールドとし、生成時にワンタイムコピーする。
   * フォームのコードビハインド・シート（`ThisWorkbook`）のファイルのアロー関数では、`this` はそのフォーム（シート・ブック）を表す（クラスを作ったフォームを `Captured_Me` に持つ）。フォームのコードビハインドの関数・変数は、フォーム名（既定のインスタンス）ではなく、クラスを作ったフォームのものを参照する。参照される関数・変数は `Public` で出力する（クラスの `private` のメソッドを `this.helper()` で呼ぶアロー関数でも、そのメソッドを `Public` で出力する）。VBA はオブジェクト モジュールに `Public` の配列・構造体の変数を置けないので、アロー関数の中からフォーム・シートのファイルの配列・構造体の変数を参照するとエラー（`E0642`）。定数は値を埋め込む。
   * 評価メソッド名は `Apply`。ランタイム（`RAS_Runtime.bas`）から遅延バインディングで呼び出す。`Invoke` は `IDispatch` のメンバー名と衝突し、クラスモジュールではコンパイル エラー（「このメンバー識別子は既にオブジェクト モジュールの中に存在しています」）になるため使えない。
   * リンターは「このラムダはクラスに変換されるため遅い」旨のヒント（Information）を出す。

### 4.2 コード変換例（ループ融合）

**RASコード:**
```typescript
const base = 10;
let arr = [1, 2, 3];
let result = arr.map(x => x * base);
```

**出力VBAコード:**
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

### 4.3 コード変換例（エスケープするラムダ）

**RASコード:**
```typescript
const base = 10;
const f = (x: double) => x * base;
let result = applyAll(arr, f);
```

**出力VBAコード (`RAS_Lambda_001.cls`):**
```vba
Public Captured_base As Long

Public Function Apply(ByVal x As Variant) As Variant
    Apply = x * Me.Captured_base
End Function
```

### 4.4 ホストのコレクション

`worksheets` / `workbooks` / `ws.shapes` / `Excel.Range` などのホスト（COM）のコレクションでも、配列と同じ書き方でメンバーを処理できる。

```typescript
const names = worksheets.filter(ws => ws.visible == xlSheetVisible).map(ws => ws.name);
worksheets.forEach((ws, i) => { ws.cells(1, 1).value = i; });
const data = thisWorkbook.worksheets.find(ws => ws.name == "Data");   // 見つからなければ null
```

* **対象:** 既定メンバー（`(index: any): T`）と `count` を持つホスト型。`for...of` で列挙できるものと同じで、要素の型は既定メンバーの戻り値の型 `T` になる。
* **使えるメソッド:** `map` / `filter` / `forEach` / `reduce` / `some` / `every` / `find` / `findIndex` と、メンバーを配列に写す `toArray()`。コールバックの第 2 引数は 0 始まりの通し番号（`filter` の後段では、絞り込みを通ったメンバーの中での番号。§4.1）。
* **結果は配列:** `map` / `filter` / `toArray` の結果は `T[]`（コレクションではない）。以降は配列のメソッド（`length` / `join` / `sort` / `slice` など）をそのまま使える。
* **型のメンバーが優先:** ホスト型に同名のメンバーがあれば、そちらが使われる（`range.find(...)` は Excel の `Range.Find`、`range.sort(...)` は `Range.Sort`）。
* **要素の型:** `worksheets` / `book.worksheets` は `Excel.Sheets<Excel.Worksheet>`、`charts` は `Excel.Sheets<Excel.Chart>` で、コールバックの引数にシートのメンバーが補完される。グラフ シートも含む `sheets` は `Excel.Sheets`（要素は `object`）で、メンバーは遅延バインディングになる。
* **トランスパイル仕様:** §4.1 のループ融合を `For Each` に対して行う。配列は作らない（`map` / `filter` / `toArray` の結果を除く）。プロパティの連鎖で得たコレクション（`book.worksheets`）は一度だけ評価する。通し番号は、コールバックが受け取るときだけ数える。
* **列挙中の変更:** `For Each` で直接列挙するため、コールバックの中で列挙中のコレクションを変更（シートの追加・削除など）してはならない。変更する場合は `toArray()` で写してから処理する（`worksheets.toArray().forEach(ws => ws.delete())`）。

**RASコード:**
```typescript
const names = worksheets.filter(ws => ws.visible == xlSheetVisible).map(ws => ws.name);
```

**出力VBAコード:**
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

### 4.5 範囲と末尾からの位置（`..` / `^`）

C# と同じ書き方で、配列・文字列の一部を取り出し、末尾から数えた位置を参照する。

```typescript
const last = xs[^1];          // 末尾の要素（xs[xs.length - 1]）
const body = xs[1..^1];       // 先頭と末尾を除いた写し
const head = s[..3];          // 先頭の 3 文字（s.slice(0, 3)）
for (const i of 0..n) { }     // i = 0, 1, ..., n - 1
const odd = xs[1..].step(2);  // 1, 3, 5, ... 番目の要素
const rev = xs.toReversed();  // 逆順の写し（xs は変えない）
const t = m.transpose();      // 2 次元配列の行と列を入れ替えた写し（t[c][r] は m[r][c]）
```

* **`^n`（末尾からの位置）:** `xs[^n]` は `xs[xs.length - n]`。`^1` が末尾の要素、`^0` は末尾の次（範囲の終わりにだけ意味がある）。配列・文字列の添字と範囲の端に書ける。代入（`xs[^1] = v`、`xs[^1] += 1`）もできる。2 次元配列では行・列のどちらにも書ける（`a[^1][0]`、`a[r][^1]`）。配列の外を指すと、ほかの添字と同じく実行時エラー 9（文字列は `Mid$` と同じくエラー 5）。
* **負の添字は末尾から数えない:** `xs[-1]` は従来どおり配列の外（実行時エラー 9）。末尾からは `^` で書く。
* **`a..b`（範囲）:** `a` から `b` の手前まで（`b` は含まない）。どちらの端も省略できる（`..b` は先頭から、`a..` は末尾まで、`..` は全体）。端には `^n` を書ける。
  * **添字の範囲:** `xs[a..b]` は新しい配列、`s[a..b]` は文字列を返す。元の配列は変わらない（値型の写し。構造体の要素もコピーする）。範囲は配列の中に収める（JavaScript の `slice`・VBA の `Left$` と同じく、はみ出した分は無視し、`a >= b` なら空）。`a` / `b` の負の値は 0 として扱う（`slice` と違い、末尾からは数えない）。1 次元の配列と文字列だけに使え、2 次元配列の行の切り出し、`Map`・タプル・ホストのコレクションには使えない（`E0386`）。範囲には代入できない。
  * **`for...of` の範囲:** `for (const i of a..b)` は `For i = a To b - 1` になる。`a` を省略すると 0。終わりは省略できず、`^` は使えない。`b` は最初に一度だけ評価する。ループ変数の型は `int`（端が `long` なら `long`）。本体でループ変数に代入すると（`let`）、変数は隠れたカウンターの写しになり、代入は次の繰り返しに影響しない（JavaScript と同じ）。
  * **書ける場所:** 範囲は添字の中と `for...of` の列挙対象にだけ書ける。変数に入れる・引数に渡すことはできない（`E0386`）。
  * **優先順位:** `..` はすべての演算子より弱い。`xs[0..n - 1]` は `0..(n - 1)`、`xs[c ? 1 : 2..]` は `(c ? 1 : 2)..` になる。`^` は C# と同じく単項演算子の強さで結び付くので、式には括弧が要る（`xs[^(i + 1)]`。`xs[^i + 1]` は `(^i) + 1` でエラー）。
* **`step(n)`:** 先頭から `n` 個おきの要素を集めた新しい配列（Python の `xs[::n]`）。`n` は 1 以上（定数で 0 以下なら `E0386`、実行時は エラー 5）。範囲と組み合わせて `xs[1..].step(2)`、逆順は `xs.toReversed().step(2)`（Python の `xs[::-2]`）。
* **`toReversed()`:** 逆順の新しい配列。`reverse()` は JavaScript と同じく配列そのものを並べ替える（戻り値は `void`）。範囲・`step`・`slice`・`toReversed` はどれも新しい配列を返し、元の配列を変えない。
* **`transpose()`（2 次元配列）:** 行と列を入れ替えた新しい 2 次元配列を返す（`m` が `r` 行 `c` 列なら `c` 行 `r` 列で、`t[j][i]` は `m[i][j]`。Excel の `TRANSPOSE` と同じ）。元の配列は変えない。型は元と同じ `T[][]`（`toArray()` の `cellValue[][]` も `cellValue[][]`）。空の配列（列が 0）なら空の配列。`Application.Transpose`（`WorksheetFunction.Transpose`）と違い、要素数の上限（65,536）や 1 次元への変換、`Variant` の配列への変換は起きない。
* **2 次元配列の行ごとのメソッド:** 2 次元配列（`T[][]`）の `map`・`filter`・`forEach`・`reduce`・`some`・`every`・`find`・`findIndex` は、1 行ずつ（`T[]` の写し）をコールバックに渡す。`filter` は条件に合う行の 2 次元配列、`find` は行（無ければ空の配列）を返す。行の取り出し・`for...of`・`push` は下の「2 次元配列の行」。
  ```typescript
  const rows = lines.map(s => s.split("\t"));       // 配列を返す map は 2 次元配列
  const errors = rows.filter(r => r[1] == "エラー");  // 行ごと
  const names = rows.map(r => r[0]);                  // 1 次元の配列
  ```
  * **配列を返す `map`:** 1 行ごとに配列を返す `map` は 2 次元配列になる。列の数は最も長い行の長さで、短い行の残りは型の既定値（`""`・`0` など）。すべての行が空なら空の配列。2 次元配列を返すコールバックはエラー（`E0370`）。
  * **トランスパイル仕様:** 行は、ループの中で 1 次元の一時配列に写してからコールバックに渡す。結果が 2 次元配列のときは、行をいったん `Variant` の配列に集め、最も長い行の長さで `ReDim m(0 To 行数 - 1, 0 To 列数 - 1)` して写す。2 次元配列のリテラル（`[[1, 2], [3, 4]]`）は、`ReDim` と各セルへの代入になる（行がリテラルでなければ、上と同じく行を集めて写す）。
* **2 次元配列の行:** 2 次元配列は行と列の大きさが決まった表（VBA の 2 次元配列）で、すべての行が同じ長さ（列の数）を持つ。
  ```typescript
  const rows: string[][] = [];
  for (const line of lines) {
      rows.push(line.split("\t"));     // 行を足す
  }
  const head = rows[0];                // 行の写し（string[]）
  for (const r of rows) { }            // 1 行ずつの写し
  rows[1][2] = "済";                   // 要素には書き込める
  ```
  * **`m[i]`（行の取り出し）:** 行 `i` の写し（`T[]`。長さは列の数）を返す。`m[^1]` は最後の行。行の外を指すと実行時エラー 9。写しなので、代入（`m[i] = r`）・`push` などの書き換えるメソッドの対象にするとエラー（`E0321`）。要素は `m[i][j]` で読み書きする（写しを作らない）。
  * **`for...of`:** 1 行ずつの写しをループ変数に入れる。
  * **`m.push(row)`:** 最後の行の後ろに `row` を足す。`row` が列の数より長ければ配列の列を増やし（ほかの行の増えた列は型の既定値）、短ければ残りの列を既定値にする（配列を返す `map` と同じ）。列が 0 のままになる（空の配列に空の行を足す）ときは何も足さない。
  * **トランスパイル仕様:** 行の取り出しと `for...of` は、行の範囲を確かめて（外なら `Err.Raise 9`）1 次元の一時配列（`for...of` ではループ変数）に要素を写す。`push` は、VBA の `ReDim Preserve` が最後の次元（列）しか変えられないため、1 行多い新しい配列に写してから代入する（`ReDim t(0 To 行数, 0 To 列数 - 1)`、二重の `For` の写し、`m = t`、新しい行の各セルへの代入）。ループの中で `push` するローカルの 2 次元配列は、1 次元の配列と同じく容量（行数）を倍々に確保して写しの回数を減らし、ループの後で長さに切り詰める（§13.3）。ループの中で `m[^k]` を使う配列は、容量を確保する対象にしない（末尾が容量の末尾になるため。1 次元の配列も同じ）。
* **トランスパイル仕様:** 範囲・`step`・`toReversed` は、`slice` と同じく `ReDim` と `For` の写しに展開する（関数呼び出しにしない。構造体の配列にも使える）。`transpose()` は `ReDim t(0 To 列数 - 1, 0 To 行数 - 1)` と二重の `For` の写し（`t(j, i) = m(i, j)`）に展開する（行数は `RAS_Len`、列数は `RAS_Len2`。列数が 0 なら `Erase`）。変数の初期化・代入では、変数に直接作る。端は `RAS_ClampRange`（0〜長さに収める）で求める。文字列の範囲はランタイムの `RAS_StrRange`、`xs[^n]` は `xs(RAS_Len(xs) - n)`、`s[^n]` は `Mid$(s, Len(s) - n + 1, 1)` になる。

**RASコード:**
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

**出力VBAコード:**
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

### 4.6 `any` に入れた VBA の配列（複数の添字・`redim` / `redimPreserve` / `erase`）

RAS の配列（`T[]` / `T[][]`）は 0 始まりで、大きさは RAS が管理する（§13.3）。一方、手書きの VBA は、配列を `Variant` に入れて任意の下限・複数の次元で使う（`ReDim a(1 To n, 1 To 3)`、`v = Range("A1:C10").Value` の後の `v(i, j)`、`LBound(v, 2)`）。こうしたコードをそのまま書けるように、`any`（VBA の `Variant`）に入れた配列を、VBA と同じ添字で扱う書き方を用意する。新しく書くコードでは、型の付いた配列（`T[]`）と `range.toArray()` を使う。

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

* **複数の添字 `v[i, j]`:** 添字をカンマで区切って書く（`v[i, j]`、`v[i, j, k]`）。VBA の `v(i, j)` になる。読み取り・代入・複合代入（`v[i, j] = x`、`v[i, j] += 1`）に使える。添字は書いたとおりに渡す（0 始まりへの補正はしない。`any` の `v[i]` と同じ）。複合代入の添字は 1 回だけ評価する。
  * 使えるのは、遅延バインディングで添字を参照できる型（`any`・`cellValue`・`object`）だけ。結果の型は `any`（`cellValue` の要素は `cellValue`）。
  * 型の付いた配列・タプル・`Map`・文字列にカンマ区切りの添字を書くとエラー（`E0417`）。2 次元配列 `T[][]` の要素は `a[r][c]` と書く。
* **`redim(a, 下限, 上限, …)`:** `ReDim a(下限 To 上限, …)`。`a` に、その範囲の添字を持つ新しい配列（`Variant()`）を入れる。要素は `Empty`（RAS では `null`。`a[i] == null`）。下限と上限（どちらも含む。`int`）を次元ごとに 2 つずつ書く（1〜60 次元）。`a` がそれまで持っていた値は捨てる。
* **`redimPreserve(a, 下限, 上限, …)`:** `ReDim Preserve a(…)`。要素を残して大きさを変える。VBA と同じく、変えられるのは最後の次元の範囲だけで、次元の数は変えられない（実行時エラー 9）。要素は先頭から順に残る（下限を変えると添字がずれる）。`array(...)`・`split(...)` の配列や、複数セルの `range.value` にも使える。配列を持っていない変数（`Empty` など）には使えない（実行時エラー 13）。
* **`erase(a)`:** `Erase a`。配列の要素と添字の範囲を捨てる。`isArray(a)` は `true` のままで、`lBound` / `uBound` と添字の参照は実行時エラー 9、`for...of` は実行時エラー 92 になる（`redim` し直せば使える）。配列を持っていない変数には使えない（実行時エラー 13）。
* **1 番目の引数:** 型が `any` で、代入できる変数。ローカル変数・引数（`byref` を含む）・モジュール変数・クラスのフィールド（`this.f`）。`const` の変数は不可（`E0323`）。式・配列の要素・プロパティ・ホストのメンバーは不可（`E0418`）。型の付いた配列（`T[]`）も不可（`E0418`。`push` で伸ばすか `new Array<T>(n)` で作り直し、`clear()` で空にする）。添字の範囲が奇数個・0 個のときも `E0418`。
* **文として使う:** 3 つとも値を返さない（`void`）。値として使うとエラー（`E0370`）。
* **組み込みの関数:** `lBound(a)` / `uBound(a, 2)`（次元は 1 から）、`isArray(a)`、`typeName(a)`（`"Variant()"`）はそのまま使える。`for (const x of a)` は `For Each` になり、すべての次元の要素を、1 番目の添字が先に進む順（`a[1, 1]`、`a[2, 1]`、…、`a[1, 2]`、…）でたどる。
* **値としての配列:** VBA の配列は値である。`any` の変数への代入（`const b = a`）、`any` の引数（`ByVal … As Variant`）、関数の戻り値は配列の写しになる（生成コードの `RAS_Assign` は、オブジェクトなら `Set`、それ以外は代入＝コピー）。呼び出し先で書き換えた結果を受け取るには `byref` の引数にする。要素に入れたオブジェクトは参照のまま。
* **ほかのオブジェクトのフィールド:** `obj.grid[i, j] = x`（`this` 以外のオブジェクトのフィールドに入れた配列の要素への代入）は、VBA がフィールドの値の写しに書き込むため、元の配列は変わらない。そのクラスのメソッドの中（`this.grid[i, j] = x`）で書き換えるか、変数に取り出して書き換えてから戻す。
* **セルの値:** 複数セルの `range.value`（`cellValue`）は、VBA では 1 始まりの 2 次元配列である。`const v: any = Excel.errorToNull(ws.range("A1:C10").value)` の後、`v[1, 1]`・`lBound(v, 2)`（= 1）・`uBound(v, 1)` と書ける。`range.toArray()` は 0 始まりの RAS の配列（§9.2.1）で、`any` に入れても 0 始まり（`a[0, 0]`）。`redim` で作った配列は `range.value = a` で書き込める（2 次元は行と列、1 次元は 1 行）。
* **型のある配列（`int[]` など）への `redim`:** VBA の `Dim a() As Long` / `ReDim a(1 To n)` にあたる。1 次元の配列は、その添字の範囲を持ち、新しい要素は要素の型の初期値（`0`・`""` など）になる。`length`・`for...of` は 0 から数え、添字の範囲は `lBound` / `uBound` で読む。デバッグ実行でも同じに動く（代入した写しも同じ範囲を持つ）。
* **デバッグ実行（JavaScript ランタイム、§14.10）:** `redim` で作った配列は、次元ごとの下限・上限を持つ値として動く（次元の数に制限はない）。添字の参照・`lBound` / `uBound`・`isArray`・`typeName`・`for...of`・代入や `any` の引数でのコピー・`Excel.errorToNull`・`range.value` への書き込み・テストの `toEqual` が対応する。実行時エラーの番号（9・13・92）も VBA に合わせる。Excel 互換レイヤー（と Excel に接続したとき）の複数セルの `range.value` / `value2` / `formula` は、1 始まりの 2 次元配列として `v[i, j]`・`lBound` / `uBound`・`for...of`・`redimPreserve` に使える。VBA と違う点:
  * `redim` で作った配列を、`range.value`（と数式・`WorksheetFunction` の引数）以外のホストのメンバー（リスト ボックスの `list` など）に渡すことには対応していない。
  * VBA は `split(...)` の配列（`String()`）を `redim` / `redimPreserve` しても `String()` のままにする。デバッグ実行では要素の型を区別せず、新しい要素は `null`（VBA では `""`）。
  * 型の付いた 2 次元配列（`T[][]`）を `any` に入れてから `redimPreserve` することには対応していない（1 次元として扱う）。

---

## 5. エラーハンドリング

TypeScriptの `try ... catch ... finally` をベースとしつつ、VBAの `On Error GoTo` と `On Error Resume Next` を安全に表現する。

### 5.1 標準の例外捕捉（中断型）

`catch (e)` は `On Error GoTo` のラベルジャンプに変換し、エラー発生時点で `try` ブロックを中断する。

* `e` は `RAS_Error` 型（`code`, `description`, `source`, `rasFile`, `rasLine` を持つ）。catch 突入時に `Err` の内容をコピーする。
* **ハンドラの正しい脱出（罠回避）:** VBAではエラーハンドラ内から `Resume` せずに処理を続けると「ハンドラ実行中」状態が残り、以後のエラーが捕捉されない。コンパイラは catch 本体の実行後、必ず `Resume RAS_EndTry_N` でハンドラ状態を解除してから後続処理へ合流させる。
* **1プロシージャ内の複数 `try`・ネスト:** VBAはプロシージャ内で有効なハンドラが1つしかないため、プロシージャ共通のハンドラ `RAS_Handler:` を1つ生成し、現在の try 識別子 `ras_tryId` を `Select Case` で振り分ける。内側 try を抜けた時点で外側の try 識別子に戻す。
* **`throw`:** `throw new Error("msg")` は `Err.Raise vbObjectError + 513, <ソース>, "msg"`。`throw e;`（再送出）は保存した番号・説明で `Err.Raise` する。

### 5.2 エラー無視ブロック（強行突破型：`On Error Resume Next`）

`catch` ブロック内に `resume;` 文のみを記述する特殊構文。

* **リンター制約:** `catch { resume; }` 内に他のステートメントがあればエラー。
* **トランスパイル仕様:** `try` 開始時に `On Error Resume Next`、終了時に必ず `On Error GoTo 0`（外側に try がある場合は外側のハンドラを再設定）。

**RASコード:**
```typescript
try {
    let ws = worksheets("NonExistent");
    ws.activate();
} catch {
    resume;
}
```

**出力VBAコード:**
```vba
On Error Resume Next
Set ws = Worksheets("NonExistent")
ws.Activate
On Error GoTo 0
```
（`Dim ws As Object` はプロシージャ先頭に巻き上げられる。§13.1）

### 5.3 `finally` と `using`

* `finally` は、`try` の正常終了・`return`・`break`/`continue` によるブロック脱出・catch されなかったエラーの全経路で実行されるよう、脱出経路ごとに `GoTo RAS_Finally_N` と「脱出理由」変数を用いて変換する。finally 実行後、脱出理由に応じて `Exit Function` / 外側ハンドラへの再送出等を行う。
* `using x = expr;`（TS 5.2 の Explicit Resource Management 構文）を採用する。スコープ終了時に `x.dispose()` を呼ぶ `try/finally` の糖衣構文。§10 のアプリケーション状態制御で主に使う。

---

## 6. リンター（静的解析）の主要検証ルール

エディタ上でリアルタイムに検証し、`Diagnostic` を出力する。

1. **構文エラー**
2. **`const` 再代入禁止**
3. **ラムダキャプチャ違反**
4. **`resume` ブロックの純粋性検証**
5. **`byref` へのリテラル渡し禁止**
6. **（追加）大文字小文字のみ異なる識別子の衝突:** VBA は大文字小文字を区別せず、VBE が全モジュールの識別子の大小を書き換えるため、`foo` と `Foo` の共存はエラー（§13.6）。
7. **（追加）VBA 予約語・組み込み名との衝突:** 自動リネームする旨の警告（§13.6）。
8. **（追加）`inline` 関数の再帰・展開不能:** 直接・間接再帰の `inline` 関数はエラー。
9. **（追加）非修飾の `range` / `cells` / `activeSheet` 依存:** 警告（§13.4）。
10. **（追加）`.select()` / `.activate()` / `selection` の使用:** 情報（性能・安定性）。
11. **（追加）コードページで表現できない文字:** 自動エスケープした旨の情報（§13.7）。
12. **（追加）VBA の構造制限超過の予測:** プロシージャ 64KB 制限、行継続 24 個制限等（§13.8）。
13. **（追加）最適化の可視化:** インライン展開・一括転送・ループ融合が適用された／適用できなかった箇所を Hint と CodeLens で示す（理由付き）。
14. **ホストの名前の綴り:** Excel / VBA / Office のメンバー・グローバルを VBA の綴り（`ws.Cells`、`MsgBox`）で書くと警告（`W0304`）。意味は変わらず、`ras check --fix` とクイックフィックスで camelCase に書き換えられる（§15.3.1）。
15. **`typeof` の比較:** `typeof x == "string"` のように JavaScript の型名と比較すると警告（`W0312`）。`typeof` は VBA の `TypeName` と同じ名前を返す（§2.6.4）。
16. **（追加）セルの値（`cellValue`）の使用:** エラー値（`#N/A` など）のことがある `cellValue` の値を、`isError()` などで絞り込まずに比較・演算・条件・型変換・`cellValue` 以外への代入に使うと警告（`W0313`）。VBA はエラー値のときだけ実行時エラー 13（型が一致しません）になるため（§2.6.6）。

---

## 7. ツールチェイン・アーキテクチャ構成

### 7.1 全体構成

```
┌──────────────── VS Code ────────────────┐
│ ras-vscode（薄い拡張）                    │
│  - TextMate Grammar（TS派生）            │
│  - 設定 ras.path でバイナリを指定        │
│  - `ras lsp --stdio` を起動するだけ      │
└──────────────┬──────────────────────────┘
               │ LSP (JSON-RPC over stdio)
┌──────────────▼──────────────────────────┐
│ ras（シングルバイナリ）                  │
│  parser → resolver → typecheck → HIR    │
│  → 最適化(§8,§9,§4) → VBA lowering      │
│  → emitter(.bas/.cls/ドキュメントモジュール)│
│  LSP サーバ / watch / sync クライアント  │
└──────────────┬──────────────────────────┘
               │ 共有メモリ(MMF) + COM 通知 (§14.1〜14.8)
               │ ※ブックが閉じている場合は .xlsm を直接読み書き (§14.9)
┌──────────────▼──────────────────────────┐
│ Excel  ─ RASBridge.xlam（同期用アドイン）│
│        ─ 対象ブック（.xlsm）              │
└─────────────────────────────────────────┘
```

### 7.2 実装言語

* **Rust で実装する（確定）。** 理由:
  * 依存ランタイムなしのシングルバイナリを容易に作れる（Windows x64 / arm64、CI 用に Linux / macOS も同一ソースでビルド）。
  * 同期機能で必要な Win32 API（`CreateFileMappingW`, イベントオブジェクト）と COM（ROT 経由の Excel 取得、`IDispatch` 呼び出し）を `windows` クレートで直接扱える。
  * インクリメンタル解析を前提とした LSP の応答性能。
* **パーサー:** 手書きの再帰下降パーサー（エラー回復と LSP 用の位置情報・部分木再利用を重視）。
* **採用ライブラリと参考実装:** §17 を参照。
* **プラットフォーム:** 配布対象は Windows（x64 / arm64）。ライブ同期（§14.1〜14.8）は Windows 専用。ビルド・チェック・LSP・オフライン書き込み（§14.9）は Excel にも Win32 にも依存しないため、CI 用に Linux でも動作させる。

### 7.3 CLI

| コマンド | 内容 |
|---|---|
| `ras init` | `ras.toml` と雛形を生成。`--workbook` の空のブックの「標準」のフォントは、Excel が新しいブックに使うものを PC の表示言語で選ぶ（日本語は 游ゴシック 11） |
| `ras project rename <name>` | プロジェクトの名前を変える。`ras.toml` の `project.name`（名前の英数字と `_`）、プロジェクトのフォルダーの中のブックのファイル名（`<name>.xlsm`。拡張子はそのまま）と `project.workbook`、プロジェクトのフォルダーの名前を変える（`--keep-folder`・`--keep-workbook` で変えないものを指定、`--dry-run` で表示だけ）。ブックが Excel で開いているとき、同じ名前のファイル・フォルダーがあるときは何も変えずにエラーにする。ソースの中で元のブックのファイル名を書いている箇所（`workbooks("Old.xlsm")`）は変えずに警告で示す |
| `ras check [--fix]` | 型チェック・リントのみ。`--fix` は機械的に直せる警告（§6 ルール 14）をソースに書き戻してから検査する |
| `ras build [--release]` | VBA ファイルを `build/` に出力。`--release` で最適化レベル既定 `-O2` |
| `ras watch` | 変更監視しながらインクリメンタルビルド＋ライブ同期 |
| `ras sync [--pull]` | 1回だけ Excel と同期（`--pull` は Excel → ローカル方向。ブックのファイルから `vba/` に取り込む。§14.7.5） |
| `ras pack [<book>]` | Excel を起動せず、ブックファイル内の VBA プロジェクトを直接書き換える（§14.9）。`--via-excel` で不可視の Excel 経由の書き込みに切り替え（§14.9.5） |
| `ras unpack [<book>]` | Excel を起動せず、ブックファイルから VBA ソースを `vba/` に取り出す（§14.9） |
| `ras lsp --stdio` | LSP サーバとして起動（VS Code 拡張から呼ばれる） |
| `ras setup [--check] [--yes] [--disable]` | 「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」設定（ユーザー同意の上でレジストリ `AccessVBOM` を設定）と RASBridge のインストール（現行版は RASBridge を使わないので設定だけ。§14.9.6） |
| `ras typegen <TypeLib>` | COM タイプライブラリから RAS 型定義（`.d.ras`）を生成 |
| `ras fmt` | フォーマッタ |
| `ras test [<file>...]` | `test/` のテストを実行する（§14.12）。既定は Excel を使わずExcel 互換レイヤーで実行し、`--excel` で実際の Excel に対して実行する。`--reporter json` で結果を JSON で出力 |
| `ras run [<Module.proc>]` | 関数を Excel なしで実行し、出力・エラー・変更されたセルを表示する（§14.13）。`--json` で結果を JSON で出力 |
| `ras book dump [<book>]` / `ras book diff <before> <after>` / `ras book grep <text> [<book>]` / `ras book view [<book>]` / `ras book samples <recipe>` / `ras book new <book>` | ブックの中身をテキストで出力する・2 つのブックを比べる・全シートを検索する・グリッドで表示する（§14.14） |
| `ras sheet add` / `copy` / `remove` / `rename` / `list` | シートの追加・複製・削除・名前の変更を、ブックと `objects/` のファイルに一緒に行う（§14.16） |
| `ras excel run <Module.proc> [引数…]` / `ras excel compile` / `ras excel compare` | ブックのコピーにプロジェクトを書き込み、起動した Excel で関数を実行する・VBA をコンパイルする。ダイアログを読み取って応答し、エラーの位置を `.ras` で示す（Windows のみ。§14.17） |
| `ras explain [<code>]` / `ras cheatsheet` | エラー・警告のコードの説明（§14.15）、構文の早見表を表示する |
| `ras doc <名前>` | 型定義の API（シグネチャ・説明・VBA での名前・互換レイヤーで使えるか）を表示する（§14.15） |

### 7.4 VS Code 拡張の責務（最小）

* `ras.path` 設定（未設定時は PATH から検索）でバイナリを起動し、LSP クライアントとして接続するのみ。
* コマンドはすべて LSP の `workspace/executeCommand` に委譲: 「生成 VBA を表示」「ブックと同期」「シートを追加」「シートを複製」「シートを削除」「シートの名前を変更」（§14.16）「Excel で開く」「マクロを実行」「フォームを Excel で実行」。
* ステータスバーに同期状態（接続先ブック・未同期件数・ドリフト警告）を表示。
* IntelliSense（メンバー一覧・クイック情報・パラメーター情報等）はすべて LSP サーバ側（`ras lsp`）が提供し、拡張側は独自実装を持たない（§16）。

### 7.5 出力構成（ビルド成果物）

* `.ras` ファイルごとに 1 つのモジュール（§12.1.1）。`src/` のファイルは標準モジュール（`.bas`）、`objects/` のファイル（§12.2）はシート・`ThisWorkbook` のモジュールのコード（`build/<コード名>.doccls`）
* `class` 宣言に対応する `.cls`
* `ThisWorkbook` に足す初期化の呼び出し（§12.3）
* エスケープしたラムダの `RAS_Lambda_XXX.cls` 群
* ランタイムライブラリ `RAS_Runtime.bas`（実際に使用された関数のみ出力する tree shaking を行う）
* ソースマップ `build/*.rasmap`

---

## 8. 最適化: インライン展開とループ内自動展開

VBA は関数呼び出しのオーバーヘッドが大きい（特に引数が `Variant` の場合やモジュールを跨ぐ場合）。RAS は以下の2つの仕組みで呼び出しを削減する。

### 8.1 `inline` キーワード（明示的インライン）

```typescript
inline function clamp(v: double, lo: double, hi: double): double {
    return v < lo ? lo : (v > hi ? hi : v);
}
```

* `inline` 関数の呼び出しはすべて呼び出し元に展開される。最適化レベルに関係なく必ず展開する（`-O0` を除く。`-O0` ではデバッグ容易性を優先して通常呼び出しにする）。ただし、呼び出し元のプロシージャが VBA の 64KB 制限に近づくと、それ以降の呼び出しは展開しない（§8.2）。
* `export inline function` の場合、他モジュールやマクロ一覧から呼べるよう、通常の関数定義も併せて出力する。非 export の inline 関数は定義自体を出力しない（全呼び出しが展開済みのため）。
* 直接・間接再帰はコンパイルエラー。
* `noinline function` で自動展開（§8.2）を抑止できる。

### 8.2 ループ内の自動展開

`-O1` 以上で、ループ本体（ネストしたループを含む）内の呼び出しのうち、以下をすべて満たすものを自動展開する。

* 呼び出し先が同一プロジェクト内の RAS 関数で、ソースが利用可能
* 再帰していない、`noinline` でない
* 本体のコスト（HIR ノード数）が閾値以下（`-O1`: 40、`-O2`: 120、`ras.toml` で変更可）
* 呼び出し先に `On Error Resume Next` 型の try、`Static` 相当の状態、`using` を含まない（含む場合は展開結果のエラー状態が呼び出し元に漏れるため）
* 呼び出し先が別モジュールの `Private` なモジュール変数／関数を参照していない（展開先から見えないため）
* 展開によって呼び出し元プロシージャが VBA の 64KB 制限に近づかない（§13.8。1 つのプロシージャで展開した分が 24,000 バイトか 3,000 文を超えると、それ以降の呼び出しは展開せず、Hint で通知する。`inline` 関数も同じで、非 export の `inline` 関数は、展開しなかった呼び出しがあれば定義を出力する）

ループ外の呼び出しは、`-O2` でかつ本体が非常に小さい（コスト 10 以下）場合のみ展開する。

### 8.3 展開の意味論（保証事項）

展開後もソース上の評価順序・副作用・値渡し/参照渡しの意味を厳密に保つ。

* **値渡し引数:** 実引数を一時変数に一度だけ評価して代入する。ただし実引数が「副作用のない単純変数またはリテラル」で、かつ仮引数が本体で再代入されない場合は直接置換して一時変数を省略する。
* **`byref` 引数:** 実引数の左辺値で置換する。左辺値の添字に式が含まれる場合（`a(f(i))` など）は添字を先に一時変数へ評価して固定する。
* **ローカル変数:** `ras_inl{N}_{名前}` にリネームし、呼び出し元プロシージャの先頭に宣言を巻き上げ、展開位置で明示的に初期化する（§13.1）。
* **早期 `return`:** 本体の末尾以外の `return` は、結果変数への代入＋展開ごとに一意なラベル `RAS_InlEnd_{N}` への `GoTo` に変換する。
* **式中の呼び出し:** 展開対象の呼び出しが式の中にある場合、コンパイラはその文を A正規形（ANF）に変換し、短絡評価（`&&`, `||`）・三項演算子・ループ条件の評価タイミングを保ったまま文の列に展開する。ループ条件中の呼び出しは `Do ... If Not cond Then Exit Do ... Loop` 形に変換する。

### 8.4 コード変換例

**RASコード:**
```typescript
for (let i = 0; i < n; i++) {
    total += clamp(values[i], 0, 100);
}
```

**出力VBAコード:**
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

### 8.5 その他のループ最適化

* **`for` の `For...Next` 化:** `for (let i = a; i < b; i++)` は、`i` と `b` が本体で変更されず、ステップが定数の場合に `For i = a To b - 1` へ変換する（VBA の `For` は上限を1回だけ評価するため、JS の毎回評価と意味が一致する条件を検証する）。満たさない場合は `Do While` に変換する。
* **ループ不変式の巻き上げ:** `arr.length`, `obj.count`, 同一オブジェクトのプロパティチェーン（`ws.range("A1").font` 等）でループ内で不変と判定できるものはループ前に一時変数へ退避する。COM オブジェクトのプロパティは「ループ内でそのオブジェクトに書き込み・メソッド呼び出し・不明な関数呼び出しがない」場合のみ不変とみなす。
* **`With` ブロック化:** 同一オブジェクト式への連続したメンバアクセスは `With` に変換する。
* **文字列連結:** ループ内での `s += ...` は、ランタイムの文字列バッファ（`Space$` で確保した領域に `Mid$` で書き込む方式）に自動変換する（`-O2`）。
* **`$` 付き関数:** `Left`, `Mid`, `Trim` 等は `String` 型を返す `$` 版（`Left$` 等）を出力する。

---

## 9. Range ⇔ 2次元配列の自動一括変換

セル1つずつの読み書きは1回ごとに COM 呼び出しが発生し極めて遅い。RAS はループ内のセルアクセスパターンを検出し、**Range と2次元配列の一括転送**に自動変換する。

### 9.1 書き込み（ループ → 配列 → Range 一括代入）

**RASコード:**
```typescript
const ws = Sheet1;
for (let r = 2; r <= last; r++) {
    for (let c = 1; c <= 5; c++) {
        ws.cells(r, c).value = r * c;
    }
}
```

**出力VBAコード:**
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

### 9.2 読み込み（Range 一括取得 → 配列参照）

**RASコード:**
```typescript
let sum = 0;
for (let r = 2; r <= last; r++) {
    sum += ws.cells(r, 1).value;
}
```

**出力VBAコード:**
```vba
    If last >= 2 Then
        ras_src1 = RAS_Read2D(ws.Range(ws.Cells(2, 1), ws.Cells(last, 1)))
        For r = 2 To last
            sum = sum + ras_src1(r - 2, 0)
        Next r
    End If
```

`RAS_Read2D` は「単一セルの Range の `.Value` は配列ではなくスカラーを返す」VBA の罠を吸収し、常に **0 始まり**の2次元配列を返す。

### 9.2.1 添字規則（0 始まり）

* RAS の配列はすべて 0 始まり（§13.3）であり、Range 由来の2次元配列も例外としない。自動変換（§9.1, §9.2）・明示 API（§9.4）とも、RAS コードから見える添字は `[行 - 先頭行][列 - 先頭列]` の 0 始まりとする。
* **ゼロコピーでの再基底化:** `Range.Value` が返す配列は 1 始まりである。要素をコピーし直すと大きな範囲で無視できないコストになるため、`RAS_Read2D` は配列本体をコピーせず、`SAFEARRAY` 記述子の `rgsabound[].lLbound` を直接 0 に書き換える（`RtlMoveMemory` 使用。`Variant` 内の `SAFEARRAY*` の取得、記述子内オフセットの 32bit / 64bit 差は §11 の規則で両方出力する）。
  * 書き換えは、`cLocks = 0`・`cDims = 2`・`fFeatures` に `FADF_STATIC` / `FADF_FIXEDSIZE` が立っていない場合に限る。条件を満たさない場合は要素コピーにフォールバックする。
  * 書き込み方向は、`Range.Value` への代入が下限 0 の配列をそのまま受け付けるため、変換不要。
* **単一行・単一列:** 1 列の Range も2次元配列（`n × 1`）として扱う。1 次元配列が欲しい場合は `range.toColumn()` / `range.toRow()` を使う（こちらはコピーを伴う）。

### 9.3 変換の適用条件

コンパイラは以下をすべて満たす場合のみ自動変換する（満たさない場合は変換せず、理由を Hint で表示）。

1. **対象シート式がループ内で不変**（`const` 変数、コード名、またはループ外で確定したオブジェクト）。
2. **添字が誘導変数の一次式**（`r + k`, `c - k` の形。`k` はループ不変）で、ループ範囲から矩形領域が静的に（ループ開始前に）確定する。
3. **アクセスするプロパティが `value` / `value2` / `formula` / `formulaR1C1` のいずれか**で、変換前後で同じプロパティを使う（`.Value` を `.Value2` に勝手に変えない。日付・通貨の値が変わるため）。
4. **ループ内で同じシートに対する他の操作がない**: 書式変更・`Select`・行列の挿入削除・他のセルアクセス・シートに触れうる不明な関数呼び出し（展開できなかった呼び出し、`Application.Run`、COM メソッド呼び出し）がない。
5. **書き込みの場合、矩形内の全セルに無条件で書き込む**（条件付き書き込み・`continue`・`break` がない）。部分的な書き込みを一括化すると、書き込まないセルの数式が値で上書きされるため。
6. **書き込み領域を同じループ内で読み戻していない**（読み戻しは配列参照に置換できる場合のみ許可）。
7. **`break` / `return` / 例外による途中脱出がない**（書き込みの場合。読み込みは途中脱出可）。

### 9.4 明示的な制御

* `@bulk` をループに付けると、条件 4〜6 の一部（副作用解析で保守的に不可と判断されたもの）をユーザーの責任で無視して変換する。条件 5 を満たさない場合は、事前に `.Formula` で既存内容を読み込んでから書き戻す方式を使う。
* `@nobulk` で変換を抑止する。
* 明示 API も提供する:
  * `range.toArray(): any[][]` — 常に 0 始まりの2次元配列（§9.2.1）
  * `range.fromArray(arr)` — 配列サイズに合わせて Range をリサイズして一括代入（配列の下限は問わない）
  * `sheet.usedTable(): any[][]` — 使用範囲を一括取得

#### 9.4.1 上下左右に広げた範囲（`extend`）

`range.extend(up?: int, down?: int, left?: int, right?: int): Excel.Range` は、範囲の上に `up` 行・下に `down` 行・左に `left` 列・右に `right` 列を足した範囲を返す（`Offset` と `Resize` を組み合わせる手間を省く）。

```typescript
const r = Sheet1.range("B3:C3");
r.extend(1, 1, 1, 1);          // A2:D4
r.extend(down: 2);             // B3:C5（名前付き引数。§3.3）
r.extend(left: 1, right: 2);   // A3:E3
r.extend(undefined, 1);        // B3:C4（undefined はその辺を指定しない）
Sheet1.range("A1:D4").extend(-1, -1, -1, -1);   // B2:C3（負の数で縮める）
```

* **引数:** すべて省略でき、省略した辺は 0（広げない）。`int` を受け取り、名前付き引数（`up` / `down` / `left` / `right`）でも位置でも渡せる。存在しない引数名は `E0412`、5 個以上の引数は `E0402`。
* **元の範囲:** 変えない（新しい `Range` を返す）。行数・列数は 1 つ目の領域で数える（`Resize` と同じ）。
* **範囲外:** シートの端を越える・行数か列数が 0 以下になる場合は、実行時エラー 1004（Excel の `Offset` / `Resize` と同じ）。端で止める（切り詰める）ことはしない。
* **トランスパイル仕様:** ランタイムの `RAS_RangeExtend(rng, up, down, left, right)`（`rng.Offset(-up, -left).Resize(rng.Rows.Count + up + down, rng.Columns.Count + left + right)`）を呼ぶ。範囲の式は 1 回だけ評価する。
* **エディタ:** 補完・ホバー・パラメーター情報にシグネチャと各引数の説明を表示し、名前付き引数の名前（`up:` など）を補完する。

#### 9.4.2 行・列の番号で指定する範囲（`ws.range(上, 左, 下, 右)`）

`Excel.Worksheet` の `range` は、行・列の番号 4 つでも呼べる。`ws.range(top, left, bottom, right)` は (`top`, `left`) のセルから (`bottom`, `right`) のセルまでの範囲を返す。

```typescript
Sheet1.range(2, 4, 8, 9);              // D2:I8
Sheet1.range(1, 1, last, 0cE);         // A1:E{last}（列番号リテラル §2.2 と組み合わせられる）
```

* **引数:** 4 つとも `int`（省略できない）。1・2 個の引数は従来どおり（`range("A1")`、`range("A1", "B2")`）で、3 個はエラー（`E0402`）。
* **範囲外:** 0 以下や、シートの行数・列数を超える番号は実行時エラー 1004（`Cells` と同じ）。上下・左右が逆でも、2 つのセルを含む範囲になる（`Range(Cell1, Cell2)` と同じ）。
* **トランスパイル仕様:** `ws.Range(ws.Cells(top, left), ws.Cells(bottom, right))` を出力する。シートの式は 1 回だけ評価する（変数・コード名でなければ一時変数に入れる）。
* **エディタ:** ホバーと補完の詳細に、もう 1 つの呼び方として `range(top: int, left: int, bottom: int, right: int): Excel.Range` を表示する（パラメーター情報は §16.2）。


#### 9.4.3 範囲の右下のセル（`lastCell`）

`range.lastCell: Excel.Range` は、範囲の右下のセル（最後の行・最後の列のセル）を返す読み取り専用のプロパティ。

```typescript
const last = Sheet1.usedRange.lastCell;           // 使われている範囲の右下のセル
const lastRow = Sheet1.usedRange.lastCell.row;    // 使われている最後の行
Sheet1.range("B3:D9").lastCell;                   // D9
```

* **複数の領域:** 1 つ目の領域の右下のセル（`Rows.Count` / `Columns.Count` と同じく 1 つ目の領域で数える）。1 つのセルなら、そのセル自身。
* **使い方の誤り:** `()` を付けて呼ぶ（`lastCell()`）と `E0382`、代入すると `E0325`。返したセルのプロパティ（`lastCell.value = 1`）には代入できる。
* **トランスパイル仕様:** ランタイムの `RAS_LastCell(rng)`（`rng.Cells(rng.Rows.Count, rng.Columns.Count)`）を呼ぶ。範囲の式は 1 回だけ評価する。
* **エディタ:** 補完・ホバーにプロパティとして表示する。

### 9.5 Range・シート・ブックの拡張メソッド（RAS標準ライブラリ）

表の見出しを探す、結合セルを 1 つのセルとしてたどる、最終行を数える、見出しで列を選んで表を読み書きするといった、Excel のマクロでよく書く処理を、RAS標準ライブラリの拡張メソッドとして用意する（§3.2.4。インポートなしで使える）。名前と引数は xljs（`cool0707/xljs`）の同じ働きの API（`sheet.find` / `findAll`、`lastRow`、`toRowObjects` の `pick` / `untilBlank`、`book.sheet`、`book.copySheet`）に合わせている。

| メンバー | 内容 |
|---|---|
| `ws.find(what, match?, strict?, visibleOnly?, order?): Excel.Range` | シートで一致する最初のセル（なければ `null`） |
| `ws.findAll(…)` / `range.findAll(…): Excel.Range[]` | 一致するすべてのセル |
| `ws.findByHeaders(column, row, strict?, visibleOnly?)` / `range.findByHeaders(…)` | 列の見出しと行の見出しが交わるセル |
| `range.stepOffset(rows?, columns?, visibleOnly = true)` | 結合セルを 1 つと数え、非表示の行・列を飛ばして動いたセル |
| `range.stepResize(rows = 1, columns = 1, visibleOnly = true, withinBorders = false)` | 同じ数え方で広げた範囲 |
| `ws.lastRow(skipBlank?)` / `ws.lastColumn(skipBlank?)`、`range.lastRow(…)` / `range.lastColumn(…)`: `int` | 値か数式のある最後の行・列の番号（なければ 0） |
| `cell.readTable(pick?, untilBlank?): cellValue[][]` | 見出しの行の左上のセルから始まる表のデータ |
| `cell.writeTable(values, pick?)` | 表の見出しの下に書き込む |
| `book.sheet(name)` / `book.copySheet(sheet, name?, before?, after?)` | 名前・正規表現でシートを返す / シートをコピーする |
| `workbooks.opened(path)` / `workbooks.ensureOpen(path, readOnly?, updateLinks?)` | 開いているブック / 開いていなければ開く |

#### 9.5.1 探す（`find` / `findAll` / `findByHeaders`）

```typescript
const name = Sheet1.find("氏名");                          // 「氏　名」（全角の空白入り）にも一致する
const total = Sheet1.find(/^合計/);                         // 正規表現
const codes = Sheet1.columns(1).findAll(/^A-\d+$/, visibleOnly: true);
const april = Sheet1.findByHeaders("4月", "売上");          // 列の見出し「4月」と行の見出し「売上」が交わるセル
```

* **探すセル:** 値のあるセル（シートは使われている範囲、範囲はその中の使われている範囲）。結合セルは左上のセルとして 1 回だけ見つかる（左上以外のセルは値が空なので）。エラー値のセルは見つからない。複数の領域からなる範囲は、領域の順に探す。
* **`what`:** 文字列はセルの文字と比べる（数値・日付のセルは、値を文字にしたもの（`"1200"`）と表示されている文字（`"1,200"`）の両方）。正規表現（`VBScript.RegExp`、§2.8）はセルの文字に当てる。数値・日付は値（`CDbl`）で、真偽値は真偽値のセルの値と比べる。
* **`match`:** `"whole"`（既定。セル全体）か `"partial"`（セルの一部）。ほかの文字列は例外。
* **`strict`:** `false`（既定）では、文字列を全角を半角に、大文字を小文字にし、空白（全角の空白・タブ・改行）を取り除いてから比べる（`StrConv(…, vbNarrow)`。カタカナも半角になる）。正規表現は、元の文字に当てて一致しなければ、全角を半角にした文字にも当てる。`true` ではそのまま比べる。
* **`visibleOnly`:** `true` なら、行か列が非表示（フィルターで隠れた行を含む）のセルを除く。既定は `false`。
* **`order`:** `"rows"`（既定。行ごとに左から）か `"columns"`（列ごとに上から）。
* **`findByHeaders(column, row)`:** 範囲（シート）から見出し `column` を行ごとの順で、見出し `row` を列ごとの順で探し、`column` の列と `row` の行が交わるセルを返す。どちらかがなければ `null`。
* **Range の `find`:** Excel の `Range.Find` があるため、範囲で探すのは `findAll`（最初の 1 つは `findAll(…)[0]`、または Excel の `find`）。

#### 9.5.2 セルをたどる（`stepOffset` / `stepResize`）

```typescript
const value = Sheet1.find("氏名").stepOffset(0, 1).value;   // 見出しの右（結合された入力欄でも 1 つ右）
const body = Sheet1.find("明細").stepOffset(1, 0).stepResize(5, 3);
const box = Sheet1.range("B2").stepResize(10, 10, withinBorders: true);   // 罫線の枠の中だけ
```

* **数え方:** 結合セルは 1 つのセルとして数え（`A1:B1` が結合なら、A1 から 1 列右は C1）、行き着いたセルが結合セルなら、その左上のセルを返す。結合セルを通り抜けても、動いている列（行）は変わらない（B 列から下へ、`A2:B2` の結合セルを通り抜けて B3 へ。結合セルの左上の A 列には移らない。`F1:G1` の G1 から 1 行下は G2）。`visibleOnly`（既定 `true`）なら、非表示の行・列を数えずに飛ばす。`Offset` / `Resize` と違い、結合セル・非表示の行と列のある帳票でも、見た目のとおりに動ける。
* **`stepOffset(rows, columns)`:** 列を先に、行を後に、1 つずつ動く。範囲が複数のセルなら、各セルを動かしたものを合わせた範囲（`Union`）。シートの外に出ると実行時エラー 1004。
* **`stepResize(rows, columns)`:** 範囲の左上のセル（結合セルならその左上）から、右へ `columns` 個、下へ `rows` 個たどったセルを合わせた範囲。飛ばした行・列は含まない（複数の領域になる）。`withinBorders` なら、罫線の枠が続く間だけ広げる: 右のセルは、上・下の罫線が最初のセルと同じで、左の罫線が最初のセルの右の罫線と同じ間。下の行は、上の罫線が最初のセルの下の罫線と同じで、左端・右端の罫線が最初の行と同じ間（色・線の種類・太さを比べる）。

#### 9.5.3 最終行・最終列（`lastRow` / `lastColumn`）

```typescript
const last = Sheet1.lastRow();                          // シートで値か数式のある最後の行
const lastA = Sheet1.columns(1).lastRow();              // A 列の最終行
const lastHead = Sheet1.rows(1).lastColumn();           // 1 行目の最終列
const filled = Sheet1.columns(3).lastRow(skipBlank: true);   // 結果が "" の数式を数えない
```

* **数えるセル:** 値か数式のあるセル（`Find("*", LookIn:=xlFormulas, SearchDirection:=xlPrevious)`。結果が `""` の数式も数える）。`End(xlUp)` と違い、非表示の行・フィルターで隠れた行も数え、何もない列は 0（1 ではない）。値のある結合セルは、結合の最後の行（列）まで数える。書式だけのセルは数えない。
* **`skipBlank`:** 値が空か空白（全角の空白も）だけのセル（結果が `""` の数式を含む）を数えない。
* **範囲:** 範囲の中の使われている範囲で数える。シートの `lastRow()` は `usedRange.lastRow()`。

#### 9.5.4 表の読み書き（`readTable` / `writeTable`）

```typescript
// 見出しの行の左上のセルから、表の列を見出しで選んで読む（2 次元配列。見出しの行は含まない）
const rows = Sheet1.find("コード").readTable(["コード", /金額|売上/, null, 3], untilBlank: true);
// 見出しの下に、列を見出しで選んで書く（ほかの列はそのまま）
Sheet2.range("A1").writeTable(rows, ["コード", "金額"]);
```

* **表:** 見出しの行は、このセル（範囲なら左上のセル）から右へ、最初の空のセルの手前まで。データは見出しの下の行から、表の列の最終行（`lastRow`）まで。表がなければ 0 行の配列。
* **`pick`:** 読む（書く）列と並び。見出しの文字列（`strict: false` の `find` と同じく、全角と半角・大文字と小文字・空白の違いを区別しない）、正規表現、表の左端からの位置（`int`。0 から）、`null`（読むときは空の列、書くときは飛ばす）。見つからない見出しは例外（メッセージに表の見出しの一覧を出す）。省くと表のすべての列。
* **`untilBlank`:** 表の列がすべて空の行を表の終わりとし、その下（合計・注記）を読まない。
* **`writeTable(values, pick)`:** `values` の列 `j` を `pick[j]` の列に、見出しのすぐ下から書く（列ごとに 1 回の書き込み）。`pick` を省くと、表の左端から `values` をそのまま書く（`fromArray`）。`values` は型の付いた 2 次元配列（`T[][]`）。

#### 9.5.5 シートとブック（`sheet` / `copySheet` / `opened` / `ensureOpen`）

```typescript
const ws = thisWorkbook.sheet(/^\d+年\d+月$/);        // 名前が一致する最初のワークシート（なければ null）
const next = thisWorkbook.copySheet(Sheet1, "5月");     // 元のシートのすぐ後ろにコピーして名前を付ける
const src = workbooks.ensureOpen(path, readOnly: true); // 開いていればそのブック、なければ開く
const book = workbooks.opened("売上.xlsx");             // 開いていなければ null
```

* **`book.sheet(name)`:** 文字列は同じ名前のワークシート。なければ、全角と半角・大文字と小文字・空白の違いを区別せずに比べて、該当が 1 つだけならそのシート。正規表現は名前（と全角を半角にした名前）に当てて、最初に一致したシート。なければ `null`。グラフシートは対象外。
* **`book.copySheet(sheet, name, before, after)`:** `Worksheet.Copy` でコピーし、コピーしたシートを返す（`ActiveSheet` ではなく、置いた位置のシートを返す）。`before` / `after` を省くと、同じブックなら元のシートのすぐ後ろ、ほかのブックなら末尾。`name` を付けられないとき（同じ名前のシートがある、使えない文字がある）は、コピーしたシートを確認なしで削除して、そのエラーを投げる。
* **`workbooks.opened(path)`:** 開いているブックのうち、名前（`Workbook.Name`）が `path` の最後の部分と同じもの（大文字小文字を区別しない）。Excel は同じ名前のブックを 2 つ開けないため、名前で決まる。
* **`workbooks.ensureOpen(path, readOnly, updateLinks)`:** `opened(path)` があればそれを、なければ `workbooks.open(path, updateLinks:, readOnly:)` で開いたブックを返す（`path` が空なら例外）。

---

## 10. アプリケーション状態の制御（1行 API）

画面更新・イベント・自動計算等の停止/再開を1行で行えるランタイム API を提供する。

### 10.1 API 一覧

| RAS | 内容 |
|---|---|
| `using _ = fastMode();` | 画面更新・イベント・自動計算・警告表示・ステータスバーの表示を停止し、スコープを抜けると（エラー時も）元の状態に戻す |
| `using _ = fastMode({ calc: false });` | 個別に除外指定可（`screen`, `events`, `calc`, `alerts`, `statusBar`, `cursor`）。`interactive: false` はユーザー入力の遮断を追加する（既定は遮断しない。§10.4.5） |
| `@fast export function f() {...}` | 関数全体に `fastMode()` を適用するデコレータ |
| `suspendScreen()` / `resumeScreen()` | `ScreenUpdating` |
| `suspendEvents()` / `resumeEvents()` | `EnableEvents` |
| `suspendCalc()` / `resumeCalc()` | `Calculation`（`xlCalculationManual` ⇔ 元の値） |
| `suspendAlerts()` / `resumeAlerts()` | `DisplayAlerts` |
| `suspendAll()` / `resumeAll()` | 上記すべて |
| `status("処理中 50%")` | `StatusBar` 表示（`fastMode` 終了時に `False` に戻す） |

### 10.2 ランタイムの振る舞い

* **ネスト対応:** 各項目ごとに深さカウンタを持つ。深さ 0→1 のときだけ元の状態を保存して停止し、1→0 のときだけ保存した状態に戻す。`fastMode` を使う関数から `fastMode` を使う関数を呼んでも、内側の終了時に画面更新が再開されない。
* **元の状態を保存して戻す:** 常に `True` / `xlCalculationAutomatic` に戻すのではなく、停止前の値に戻す。
* **計算モードの罠回避:** 開いているブックがない状態で `Application.Calculation` を設定するとエラーになるため、ランタイムがガードする。
* **エラー時の復元保証:** `using` は `finally` 経由で必ず復元する。加えて、マクロ入口（§12.3）の最上位ハンドラが全カウンタを 0 に戻して状態を復元するため、未捕捉エラーで `EnableEvents = False` のまま残る事故が起きない。

### 10.3 コード変換例

**RASコード:**
```typescript
@fast
export function rebuildReport() {
    // ...
}
```

**出力VBAコード:**
```vba
Public Sub rebuildReport()
    RAS_EnsureInit
    On Error GoTo RAS_Handler
    RAS_SuspendAll
    ' ... 本体 ...
RAS_Finally_0:
    RAS_ResumeAll
    Exit Sub
RAS_Handler:
    RAS_ResetAppState
    RAS_ReportError "Report.rebuildReport", Err
End Sub
```

---

### 10.4 `DoEvents` の自動挿入

長時間ループの間に Excel が「応答なし」になるのを防ぎ、Esc キーで中断できるようにするため、コンパイラが**止まりそうな箇所に `DoEvents` を間引いて自動挿入**する。ユーザーは `DoEvents` を書かなくてよい。

#### 10.4.1 挿入箇所

ループの末尾（次の繰り返しへ戻る直前）に挿入する。対象は次のいずれかに当たるループ。

* `while` / `do-while` / 無限ループ（`for (;;)`）
* 回数が実行時まで決まらない `for` / `for-of`
* 回数がコンパイル時に分かり、かつ閾値以上（既定 10,000 回）の `for`
* 本体に COM 呼び出し、ファイル I/O、またはループを含む関数呼び出しを含むループ

ネストしたループの扱い:

* 原則として最も内側の対象ループに入れる。
* ただし最も内側のループの回数が定数で小さい場合（`for (let c = 0; c < 5; c++)` など）は、1つ外側のループに入れる。
* 1つのループの入れ子に入れるのは1か所だけとする。

ループ以外では、標準ライブラリの `sleep(ms)` / `waitUntil(...)` が待機を短く分割し、その間で `DoEvents` を呼ぶ。

#### 10.4.2 間引き

`DoEvents` は1回の呼び出しが重いため、2段階で間引く。

1. **カウンタ判定（ループ内に展開する）:** 1回の加算とビット演算だけの判定。`RAS_Yield` の呼び出しは N 回に1回に抑える。
2. **時間・入力判定（`RAS_Yield` 内）:**
   * 前回の `DoEvents` から一定時間（既定 100ms）が経ったとき、または `GetInputState()` が保留中の入力（マウス・キー）を報告したときだけ `DoEvents` を呼ぶ。
   * `RAS_Yield` は前回の呼び出しからの経過時間を見て N を自動調整する。概ね 10ms ごとに呼ばれるよう、N は 2 のべき乗の範囲で増減させる。

**出力VBAコード（ループ側）:**
```vba
    Do While ras_cond1
        ' ... 本体 ...
        ras_y1 = ras_y1 + 1&
        If (ras_y1 And ras_yieldMask) = 0& Then RAS_Yield
    Loop
```

**出力VBAコード（ランタイム側、概略）:**
```vba
Public Sub RAS_Yield()
    Dim now_ As Double
    now_ = RAS_TickMs()                ' GetTickCount の 49.7 日の折り返しを補正した値
    RAS_AdjustYieldMask now_           ' 前回呼び出しからの間隔で ras_yieldMask を増減
    If GetInputState() <> 0 Or now_ - ras_lastYield >= RAS_YIELD_MS Then
        ras_lastYield = now_
        DoEvents
    End If
End Sub
```

* `GetTickCount` は `Long` で返るため、そのまま引き算すると折り返し時にオーバーフロー（エラー 6）になる。ランタイムは `double` に変換し、折り返しを補正して扱う。
* `GetInputState` / `GetTickCount` の `Declare` は §11 の規則で 32bit / 64bit 両方を出力する。

#### 10.4.3 挿入しない箇所

* **ワークシート関数（UDF、`@udf`）と、そこから呼ばれうる関数:** セルの計算中に `DoEvents` を呼ぶと、再計算の不整合や異常終了を招くため。呼び出しグラフで判定する。
* **イベントハンドラ（`@on`）と、そこから呼ばれうる関数:** イベント処理中の再入を防ぐため。`@doevents` を付ければ挿入する。
* **`@init`、クラスの `Class_Terminate`**
* **§9 の一括転送に変換したループ:** 変換後は配列操作だけになり十分速い場合が多いため。回数が閾値以上なら §10.4.1 の規則で挿入する。

#### 10.4.4 明示的な制御

* `@nodoevents`: 関数・ループに付けて挿入を抑止する。
* `@doevents`: 関数・ループに付けて挿入を強制する。
* `yieldNow()`: その場で `RAS_Yield` を呼ぶ。
* `ras.toml` の `[doevents]` で全体の有効・無効、間隔、回数閾値を設定する（§15.2）。
* LSP は、挿入した箇所を CodeLens で表示する。

#### 10.4.5 `DoEvents` 中の再入と中断

`DoEvents` の間はユーザー操作やイベントが処理されるため、ランタイムは次の対策を自動で行う。

* **マクロの再入防止:** 実行中フラグ `RAS_Busy` を持つ。実行中にボタンやリボンから別のマクロ入口（§12.4）が呼ばれた場合は、実行せずステータスバーに「処理中です」と表示する。`@reentrant` を付けたマクロは除く。
* **イベント:** `fastMode` の `events` で停止していればイベントは発生しない。停止していない場合、`DoEvents` 中に発生したイベントのハンドラは通常どおり実行する。ただし、自身が実行中のハンドラへの再入は §12.2 の再入防止で無視する。
* **Esc キーでの中断:** マクロ入口で `Application.EnableCancelKey = xlErrorHandler` を設定する。`DoEvents` 中に Esc が押されるとエラー 18 として最上位ハンドラに届き、アプリケーション状態を復元して「ユーザーにより中断されました」と表示して終了する。`using` / `finally` は中断時も実行する。`@nocancel` で中断を無効にできる。
* **セル編集モードとの競合:** `DoEvents` 中にユーザーがセル編集を始めると、その後のシート操作が失敗しうる。`fastMode({ interactive: false })`（`Application.Interactive = False`）を指定すると、ユーザー入力を受け付けず、再描画と「応答なし」の回避だけを行う。

## 11. `declare`（外部 DLL 関数）の 32bit / 64bit 両対応

### 11.1 構文

TS の `declare module` 構文を転用する。

```typescript
declare module "user32" {
    function GetForegroundWindow(): ptr;
    @alias("GetWindowTextW")
    function GetWindowText(hWnd: ptr, lpString: wstr, nMaxCount: int): int;
}
declare module "kernel32" {
    function Sleep(dwMilliseconds: int): void;
    function GetTickCount64(): long;  // 64bit 専用 → §11.3
}
```

### 11.2 宣言用の型

| RAS 型 | VBA7 側 | VBA6 側 | 備考 |
|---|---|---|---|
| `ptr` | `ByVal x As LongPtr` | `ByVal x As Long` | ハンドル・ポインタ |
| `int` | `ByVal x As Long` | 同左 | |
| `short` | `ByVal x As Integer` | 同左 | |
| `byte` | `ByVal x As Byte` | 同左 | |
| `long` | `ByVal x As LongLong` | 使用不可 | |
| `float` | `ByVal x As Single` | 同左 | |
| `double` | `ByVal x As Double` | 同左 | |
| `wstr` | `ByVal x As LongPtr` | `ByVal x As Long` | 呼び出し側で自動的に `StrPtr(s)` を渡す（W 版 API 用） |
| `astr` | `ByVal x As String` | 同左 | ANSI 文字列（A 版 API 用） |
| `byref T` | `ByRef x As T` | 同左 | 出力引数・構造体 |

### 11.3 出力

すべての `declare` について、コンパイラは VBA7（PtrSafe・`LongPtr`）用と VBA6 用の両方を条件付きコンパイルで出力する。

```vba
#If VBA7 Then
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetWindowText Lib "user32" Alias "GetWindowTextW" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal nMaxCount As Long) As Long
#Else
Private Declare Function GetForegroundWindow Lib "user32" () As Long
Private Declare Function GetWindowText Lib "user32" Alias "GetWindowTextW" (ByVal hWnd As Long, ByVal lpString As Long, ByVal nMaxCount As Long) As Long
#End If
```

* `long` を含む宣言は `#If Win64 Then` 内にのみ出力し、32bit 環境で呼ばれた場合は実行時エラー（または `@fallback` で指定した代替実装）にする。リンターは `if (Platform.is64bit)` ガードの外で呼んでいれば警告する。
* ユーザーコード中の `ptr` 型変数の `Dim` も、VBA6 互換を有効にしている場合は `#If VBA7` で `LongPtr` / `Long` を出し分ける。
* `ras.toml` の `target.vba6 = false` で VBA6 用の出力を省略できる（既定は `true`）。
* 構造体（`declare struct`）は 64bit でのアラインメント差を考慮し、ポインタサイズに依存する `LenB` 等の計算をコンパイル時に両方用意する。
* 頻出 API（`Sleep`, `GetTickCount`, `CopyMemory` 等）は標準ライブラリ `import { Sleep } from "win32";` として提供し、使用されたものだけを出力する。

---

## 12. ボイラープレートの自動生成

### 12.1 モジュール共通

全モジュールに以下を自動付与する。ユーザーは記述しない。

* `Attribute VB_Name = "..."`（ファイル名から生成）
* `Option Explicit`
* `Option Compare Binary`（明示。比較の挙動をモジュール依存にしない）
* `Option Private Module`（`@macro` も `export` も持たないモジュール。マクロ一覧の汚染防止）
* クラスの `VB_PredeclaredId` 等の属性（`@predeclared` 等のデコレータから生成）

意味のあるコードの無いファイル（コメント・空行・`import` だけで、関数・変数・定数・型などを何も生成しないもの）からは、標準モジュールを生成しない（`ras build` の出力にも、同期・`ras pack` でブックに書き込むものにも含めない）。以前に生成したモジュールは、生成されなくなったものとして同期で削除される。シート・`ThisWorkbook` のファイル（§12.2）は、モジュールそのものを削除できないので、コードの無いファイルは「コードの無いモジュール」として扱う（以前に生成したコードは同期で消す。§14.6）。

#### 12.1.1 ファイルとモジュールの対応

RAS のファイルと VBA のモジュールは一対一に対応させる。あるファイルのコードがブックのどのモジュールに入るか、ブックのモジュールのコードがどのファイルから来たかを、名前だけで分かるようにするためである。

| RAS のファイル | VBA のモジュール | 備考 |
|---|---|---|
| `src/<名前>.ras` | 標準モジュール `<名前>` | |
| `objects/<シートのコード名>.ras` | そのワークシートのモジュール | §12.2。`objects/` は、VBE のプロジェクト エクスプローラーの「Microsoft Excel Objects」に当たる |
| `objects/ThisWorkbook.ras` | ブックのモジュール（`ThisWorkbook`） | §12.2 |
| `forms/<フォーム名>.ras` | そのユーザーフォームのコードモジュール | §14.11.2 |

* **ファイルのコードは、対応するモジュールにだけ出力する。** あるファイルに書いたコードを、ほかのファイルのモジュールへ書き込むことはしない。
* **モジュールのコードは、対応するファイルだけから生成する。** モジュール全体をそのファイルから生成し、ブックにあるコードの一部だけを RAS が管理することはしない。ドキュメントモジュールの RAS 管理領域は廃止した（§14.6）。例外は、コンパイラが足す定型コードだけである（`ThisWorkbook` に足す初期化の呼び出し（§12.3）、フォームの `RAS_FormInit`（§14.11.5））。
* **モジュール名:** ファイル名（ディレクトリと拡張子を除く）から決める。先頭の文字と、`_` / `-` / `.` / 空白の次の文字を大文字にし、これらの区切りは取り除く（`report.ras` → `Report`、`mod_util.ras` → `ModUtil`）。数字で始まる名前には `Mod` を前に付け、31 文字までにする。VBA の予約語と同じ名前には末尾に `_` を付ける。`src/` の標準モジュールは、Excel・Office・VBA の型（`Borders`・`Shapes`・`Collection`、列挙型を含む）や VBA の関数（`Format`・`Str`・`Left` など）と同じ名前のときも末尾に `_` を付ける（`Borders.ras` → `Borders_`）。そのままではモジュール名がプロジェクト全体でその型・関数を隠し、生成した `Dim b As Borders` やランタイムの `Format$(…)` が「モジュールではなく、変数またはプロシージャを指定してください」などのコンパイル エラーになるため（Excel 2021 で確認）。RAS のコードでは元の名前（`Borders.recolor()`）で参照し、`ras run` / `ras excel run` の `Module.func` も元の名前で指定できる。そのファイルが同じ名前のクラスを宣言している場合（`Equipment.ras` の `class Equipment`）も、クラスモジュールがその名前になるので、標準モジュールには末尾に `_` を付ける（`Equipment_`）。`objects/` のファイルは名前を変えず、ファイル名（拡張子を除く）がそのままシートのコード名（`ThisWorkbook`）である。こうして決めた名前が、大文字小文字を区別せずにほかのファイル・シート・フォームの名前と重なる場合はエラーにする（`src/Sheet1.ras` は、コード名 `Sheet1` のシートと重なるのでエラー。シートのコードは `objects/Sheet1.ras` に書く）。
* **ファイルを持たないモジュール:** 次のモジュールはコンパイラが生成するもので、対応する `.ras` ファイルを持たない。
  * `class` 宣言ごとのクラスモジュール（`<クラス名>.cls`）。1 つのファイルに複数のクラスを書ける。ジェネリクスは型引数ごとに 1 つ（§2.4）
  * `RAS_StructMap__…`（§2.5.6）、`RAS_Lambda_…`（§4.1）、`RAS_On_…`・`RAS_Events`（§12.2.3）、`RAS_Runtime`（§7.5）
* **インターフェイスのメンバーの名前:** `implements` したクラスは、インターフェイスのメンバーごとに `Private Function <インターフェイス>_<メンバー>` を出力する。VBA は、名前に `_` を含むメンバーを実装できない（実際の Excel では「オブジェクト モジュールにはインターフェイス … 用の … が必要です」のコンパイル エラーになる）ので、`_` を含むメンバーと、VBA の予約語と同じ名前で末尾に `_` が付くメンバー（`print` → `print_`）を持つインターフェイスを `implements` するとエラーにする（`E0342`）。インターフェイスの名前の `_` は問題ない。
* 同期・`ras pack` は、この対応に無いブックのコード（手書きの標準モジュール、シートのモジュールの手書きのコードなど）を RAS のファイルに変換して取り込み、対応を保つ（§14.7.1）。
* **共有するモジュール:** `ras.toml` の `[[shared]]` のフォルダーのファイル（§15.2.1）は、`into` の場所にある `src/` のファイルとして扱う（`../common/str.ras` は `src/str.ras` の標準モジュール `Str`）。

#### 12.1.2 モジュール名での呼び出し（`import` なし）

`src/` のファイルの標準モジュールの名前（§12.1.1 のモジュール名。`main.ras` → `Main`）は、シートのコード名（§12.2）と同じく、どのファイルからも `import` なしで参照できるグローバルな名前である。`Main.hoge()` は `import * as Main from "src/main"` と書いたときと同じに解決され、生成される VBA も同じ（`Main.hoge()`）。VBA でほかのモジュールの `Public` プロシージャをモジュール名で修飾して呼ぶのと同じ書き方である。

```typescript
// src/util.ras
export function bar(): int {
    return Main.hoge() + 1;     // src/main.ras の export function hoge
}

// objects/Sheet1.ras
export function baz() {
    msgBox(Util.bar());         // src/util.ras の export function bar
}
```

* **参照できるもの:** そのモジュールの `export` されたものだけ（`Main.hits` のような変数・定数、列挙型・クラスも含む）。`export` されていないものは参照できない。
* **名前:** VBA のモジュール名と同じ綴りで書く（`main.ras` は `Main`、`mod_util.ras` は `ModUtil`、`util/b.ras` は `B`）。RAS は大文字小文字を区別するので、`main.hoge()` とは書けない。
* **優先順位:** そのファイルで宣言・`import` した名前が、モジュール名より優先する（`import * as U from "src/util"` の別名も使える）。Excel / VBA のグローバルと同じ名前のモジュールは、グローバルのほうを指す。関数の中のローカル変数が、VBA で大文字小文字を区別せずにモジュール名と同じになるとき（`main` と `Main`）は、VBA ではローカル変数の名前を変えて出力する（`main_2`）。
* **相互参照:** モジュール同士が互いを参照してもよい（`import` による相互参照も同じ）。
* **修飾しない呼び出しと拡張メソッド:** 修飾しない `hoge()` と、そのモジュールの拡張メソッド（§3.2）は、`import` したときだけ使える。モジュール名だけでは、そのモジュールの拡張メソッドはスコープに入らない（どこで定義した拡張メソッドが呼ばれるかを、ファイルの `import` から分かるようにするため）。
* `forms/` のフォームとシートのコード名、`thisWorkbook` は、もとからグローバルである（§12.2、§14.11）。`test/` のファイル（§14.12）はブックのモジュールにならないので、モジュール名では参照できない（テストのファイルからは、`src/` のモジュールをモジュール名で参照できる）。

#### 12.1.3 `import` のパス

`import` の `from` には、どのファイルからでも、プロジェクトのフォルダー（`ras.toml` のあるフォルダー）からのパスを、拡張子 `.ras` を付けずに書く。書いたファイルの場所によって書き方が変わらないので、ファイルを移しても `import` はそのままでよい。

```typescript
import { padLeft } from "src/lib/str";        // src/lib/str.ras
import { setupBook } from "test/helper";      // test/helper.ras（テスト側のファイルからだけ）
import { z } from "validation";               // RAS標準ライブラリはパスなし
```

* **`/` を含むパス** はプロジェクトのファイル、**`/` を含まない名前**（`"validation"`、`"win32"`）は RAS標準ライブラリを指す。`"main"` のようにパスなしで書いた名前が `src/` のファイルの名前のときは、`E0121` のメッセージで `"src/main"` を示す。
* **`import` できるファイル:** `src/` のファイル（`[[shared]]` のフォルダーのファイルは、`into` の場所のパスで書く。§15.2.1）。テスト側のファイル（§14.12）は、テスト側からだけ `import` できる（`E0701`）。シート・`ThisWorkbook` のファイル（`objects/`）は `import` できず、フォームのファイル（`forms/`）はテストからだけ `import` できる（`E0124`。どちらもどこからでも名前で使える: `Sheet1.clearInput()`、`frmInput.show()`）。
* **相対パス（廃止）:** `./` / `../` で始まるパスは、そのファイルからの相対パスとして読み替えて動くが、警告 `W0121` を出す。`ras check --fix` とエディタのクイックフィックスで、プロジェクトのフォルダーからのパスに書き換える（`objects/Sheet1.ras` の `"../src/main"` → `"src/main"`）。以前の、`objects/` / `forms/` のファイルを `src/` にあるものとした解決（`"../main"`）も、同じく警告にして読み替える。
* **名前を取り込まない `import`:** `import "validation";`（`import {} from "validation"`）は、名前を何も取り込まないので何もしない（RAS のモジュールには、`import` したときに動くコードが無い。TypeScript の副作用のための `import` に当たるものは無い）。書き忘れとみなして警告 `W0122` を出し、`import * as validation from "validation"` / `import { … } from "validation"` の形を示す。`src/` のモジュールでは、`import` なしでモジュール名で呼べること（§12.1.2）を示す。
* エディタの補完による `import` の追加（§16.2.7）、テストの生成（§14.12.10）、VBA からの変換（§14.7.1）が書く `import` も、このパスである。

### 12.2 シート・`ThisWorkbook` のファイル（ドキュメントモジュール）

ワークシートと `ThisWorkbook` のモジュール（ドキュメントモジュール）のコードは、`objects/<シートのコード名>.ras` と `objects/ThisWorkbook.ras` に書く（`objects/` は、VBE のプロジェクト エクスプローラーの「Microsoft Excel Objects」に当たるディレクトリで、`src/`・`forms/` と並べてプロジェクトの直下に置く）。コンパイラはこのファイルを、標準モジュールではなく**そのドキュメントモジュールのコード全体**として出力する。ドキュメントモジュールは VBE でもファイルとしてインポートできないので、同期（§14.6）と `ras pack`（§14.9）がコードモジュールに直接書き込む。フォームのコードビハインド（§14.11.2）と同じ形である。

> **実装メモ（現行版）:** 本節と §12.1.1、§12.2.1〜§12.2.3、§14.6、§14.7.1〜§14.7.3、§14.9 のドキュメントモジュールの扱い、§14.16 の `ras sheet` は実装済み。§12.2.3 の `on` が生成する VBA（リスナーのクラス、`off()`、`OnAction` に設定する名前、`false` を返して取り消すこと）と、Excel で開いているブックに対する `ras sheet`（§14.16）と、Excel で複製したシートのファイルの複製（§14.7.2）は、Excel 2021 の実機で確認した。

```typescript
// objects/Sheet1.ras（コード名 Sheet1 のシートのモジュール）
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

/** 入力欄を消す（ほかのモジュールから `Sheet1.clearInput()` で呼べる）。 */
export function clearInput() {
    this.range("A2:C100").clearContents();
}
```

```typescript
// objects/ThisWorkbook.ras（ブックのモジュール）
@on("Workbook.Open")
function setup() { ... }

@on("Workbook.SheetChange")
function onAnySheetChange(sh: object, target: Excel.Range) { ... }
```

* **対象のファイル:** `objects/` の直下のファイルは、ファイル名（拡張子を除く）がコード名のワークシートのモジュールになる（大文字小文字は区別しない）。`ThisWorkbook.ras` はブックのモジュールになる。`objects/` にサブディレクトリは作れない。
  * コード名は、シートの見出しの名前ではなく、VBE のプロジェクトに表示される名前（`Sheet1` など）である。`ras.toml` の `project.workbook` のブックに、そのコード名のワークシートが無いファイルはエラーにする（`E0610`）。シートのコード名を変えたときは、ファイル名も変える（`ras sheet rename` は両方を一緒に変える。§14.16）。ブックが Excel で開かれていて同期が接続している間は、保存されたファイルではなく、開いているブックのシートで検査する（Excel で足したばかりのシートは、保存するまでファイルに無いため）。
  * ブックを指定しないプロジェクトでは、`objects/` のファイルがあることで、その名前のシートがあるものとして扱う（`types/` の `declare const Sheet1: Excel.Worksheet;` は要らない）。
  * `ThisWorkbook.ras` は、ブックのコード名を VBE で変えてあっても、ブックのモジュールに対応する。
  * グラフシートは対象外。
* **`this`:** 関数の中では、`this` がそのシート（`ThisWorkbook.ras` ではブック）を表す（VBA の `Me`）。型は `Excel.Worksheet`（`Excel.Workbook`）に、そのファイルの `export function` を加えたもの。VBA のシートモジュールと違い、修飾なしの `range(...)` / `cells(...)` はそのシートを指さない（ほかのファイルと同じく警告。§13.4）。そのシートのセルは `this.range(...)` と書く。
* **イベント:** シートのファイルでは `@on("Worksheet.<イベント>")`、`ThisWorkbook.ras` では `@on("Workbook.<イベント>")` を付けた関数がイベントを受け取る。コンパイラは VBE と同じ宣言のイベント プロシージャ（`Private Sub Worksheet_Change(ByVal Target As Range)` など）をそのモジュールに生成し、そこからハンドラを呼ぶ。
  * 同じイベントに複数のハンドラを書ける（宣言順に呼ぶ）。
  * イベントハンドラは自動的に再入防止（ハンドラ実行中に自身が発火させたイベントを無視する）を行う。`@on("...", { reentrant: true })` で解除。ハンドラで捕捉されなかったエラーは RAS のエラーダイアログで表示する。
  * ハンドラの引数はイベントの引数の先頭から順に受け取り、省略できる。`Cancel` のような `ByRef` の引数を書き換えるときは、`byref cancel: boolean` と宣言する。引数の型は、イベントの引数を渡せる型にする（`on` と同じ。`Integer` は `short`、`Range` は `Excel.Range`）。`byref` の引数は、イベントの引数と同じ型（または `any`。オブジェクトは `object` も可）にする。合わない宣言は VBA がコンパイルできない（`ByRef` 引数の型の不一致など）ため、エラー（`E0301`）。
  * `@on` は、そのイベントを起こすもののファイルにだけ書ける。次はエラーにする（`E0610`）: `src/` のファイルの関数に付けた `@on`、シートのファイルに書いた `@on("Workbook.…")`、`ThisWorkbook.ras` に書いた `@on("Worksheet.…")`。v0.9 以前の `@on("Sheet1.Change")`（コード名を書く形）も `E0610` とし、メッセージで `objects/Sheet1.ras` の `@on("Worksheet.Change")` へ移すよう案内する。
  * そのほかのエラーはフォームと共通: ないイベント（`E0611`）、引数が多すぎる（`E0612`）、引数の型が合わない（`E0301`）、関数名が生成するイベント プロシージャ名（`Worksheet_Change`）と同じ（`E0614`）。
  * シートの上の ActiveX コントロールのイベントは `@on("<コントロール名>.<イベント>")`（§12.2.1）、`WithEvents` で受け取るイベントは `@on("<変数名>.<イベント>")`（§12.2.2）で受け取る。
  * `@on` は、どのイベントを受け取るかがコンパイル時に決まる。実行時に決めるとき（同じ処理を多くのコントロールに付ける、条件によって付け外しする）は、`on` / `addEventListener`（§12.2.3）を使う。
* **変数:** トップレベルの `let` / `const` は、そのモジュールの変数・定数（`Private`）になる。初期値は、標準モジュールの変数と同じ時点で設定する。 リテラルと、先に宣言した定数どうしの整数の加減乗・文字列の連結（`const first = header + 1`）で書いた `const` は、VBA の `Const` になり、初期化を待たずに使える（標準モジュールの定数も同じ）。
* **公開:** `export function` はそのシート（ブック）の `Public` メンバーになり、ほかのモジュールから `Sheet1.clearInput()` / `thisWorkbook.refresh()` のように呼ぶ（VBA のシートモジュールの `Public` プロシージャと同じ）。シートのコード名と `thisWorkbook` はどこからでも参照できるグローバルなので、`import` は要らない（シート・`ThisWorkbook` のファイルを `import` することはできない）。このファイルから `src/` のモジュールを使うときは、モジュール名で修飾するか（`Main.hoge()`。§12.1.2）、`import` する（`import { hoge } from "src/main"`。§12.1.3）。`export` しない関数は `Private`。
  * 引数なしで呼べる `export function` と `@macro` を付けた関数は、標準モジュールと同じくマクロ入口になる（§12.4 のラップをする）。Excel からは `Sheet1.clearInput` の名前で呼ばれる（ボタンへの登録など）。
* **書けないもの（`E0650`）:** VBA がドキュメントモジュールに置けないものと、標準モジュールに置かなければ働かないものは、エラーにする。共有したいものは `src/` の標準モジュールに置き、`import` して使う。

  | 書けないもの | 理由 |
  |---|---|
  | `export` した変数・定数（`export let` / `export const`） | VBA はオブジェクト モジュールに `Public Const` と、`Public` の配列・固定長文字列・構造体の変数を置けない。変数はまとめて公開できないものとし、関数で公開する |
  | `export` した列挙型・型エイリアス、構造体（`struct`）・クラス・インターフェイス | VBA はオブジェクト モジュールに `Public Type` を置けない。ほかのファイルは、このファイルを `import` できないので型を参照できない |
  | `declare module`（DLL 関数の宣言） | ほかのモジュールから呼べる `Public Declare` をオブジェクト モジュールに置けない |
  | トップレベルの文 | `Main`（§12.4）は標準モジュールのものである |
  | `@udf` | Excel がセルの数式から呼べるのは、標準モジュールの関数だけである |
  | `@ribbon` | リボンのコールバックは、標準モジュールに置かなければ呼ばれない |
  | `@init`、拡張メソッド | プロジェクト全体で使うものなので、標準モジュールに置く |

* **シート（ブック）のメンバーと同じ名前（`E0651`）:** シート（ブック）が持つメンバーと同じ名前（大文字小文字は区別しない）の関数・変数は宣言できない（`name`、`range`、`activate`、`calculate` など。シートの上のコントロールの名前（§12.2.1）も含む）。`Sheet1.name` や `this.name` がどちらを指すか決まらなくなるため。
* **モジュールの先頭:** ほかのモジュールと同じく、`' RAS-GENERATED hash=<CRC32>`（§14.7）、`Option Explicit`、`Option Compare Binary` を出力する。`Option Private Module` はオブジェクト モジュールに書けないので出力しない。
* **コードの無いファイル:** コメントだけのファイル（§14.7.2 で作成したままのもの）と、ファイルの無いシートは、「コードの無いモジュール」として扱う（§12.1）。
* デバッグ実行（§14.10）とテスト（§14.12）でも、`this` はそのシート（ブック）を表す。Excel のないデバッグ実行は、プログラムの操作に応じてハンドラを呼ぶ（§14.10.8）。

#### 12.2.1 シートの上の ActiveX コントロール

シートに置いた ActiveX コントロール（コマンド ボタン、コンボ ボックスなど）は、VBA ではそのシートのモジュールのメンバーになり、イベントもシートのモジュールで受け取る。RAS でも、そのシートのファイルに書く。

```typescript
// objects/Sheet1.ras
@on("CommandButton1.Click")
function run() {
    this.CommandButton1.caption = "実行中…";
    rebuildReport(this.ComboBox1.text);
}

@on("ComboBox1.Change")
function kindChanged() { ... }

@on("TextBox1.KeyDown")
function keyDown(keyCode: MSForms.ReturnInteger, shift: short) {
    if (keyCode.value == vbKeyReturn) this.range("B2").select();
}
```

* **コントロールの一覧:** コンパイラは、`ras.toml` の `project.workbook` のブックのファイルから、シートごとのコントロールの名前と種類（ProgID）を読む。Excel で足したコントロールは、ブックを保存すると使えるようになる。
* **コントロールの挿入:** Excel のほか、シートプレビュー（§14.14）のリボンの開発の「挿入」の「ActiveX コントロール」（`ras book edit` の `activeX`）でも、Microsoft Forms 2.0 のコントロール（コマンド ボタン・コンボ ボックス・チェック ボックス・リスト ボックス・テキスト ボックス・スクロール バー・スピン ボタン・オプション ボタン・ラベル・トグル ボタン）をシートに置ける。名前は Excel と同じく `CommandButton1` など。プロジェクトのブックに置けば、そのままシートのファイルで `@on("CommandButton1.Click")` と書け、右クリック・図形の書式タブの「コードの表示」からイベントのハンドラーを追加できる。
* **参照:** コントロールは `this.<コントロール名>` で参照する。ほかのモジュールからは `Sheet1.<コントロール名>`。名前はブックにあるとおりに書き、そのまま出力する（§15.3.1）。型は、Microsoft Forms 2.0 のコントロール（`Forms.CommandButton.1` などの ProgID のもの）ではフォームと同じ `MSForms.CommandButton` など（§14.11.2）、それ以外のコントロールでは `object`。シートにないコントロールはエラー（`E0202`）。
* **イベント:** `@on("<コントロール名>.<イベント>")` を付けた関数がイベントを受け取る。コンパイラは VBE と同じ引数の宣言のイベント プロシージャを、RAS の命名に合わせてイベント名を小文字で始めた名前（`Private Sub CommandButton1_click()`、`TextBox1_keyDown`。VBA は大文字小文字を区別しない）でそのシートのモジュールに生成し、そこからハンドラを呼ぶ。複数のハンドラ・再入防止・エラーの表示・引数の受け取り方は、シートのイベント（§12.2）と同じ。
  * 使えるイベントは、フォームのコントロールのイベント（§14.11.2）から、フォームが起こす `Enter` / `Exit` / `BeforeUpdate` / `AfterUpdate` を除き、シートが起こす `GotFocus` / `LostFocus` を加えたもの。
  * エラー: シートにないコントロール（`E0613`）、そのコントロールにないイベント（`E0611`）、引数が多すぎる（`E0612`）、引数の型が合わない（`E0301`）、関数名が生成するイベント プロシージャ名（`CommandButton1_click`）と同じ（`E0614`）。
  * Microsoft Forms 2.0 以外のコントロール（種類の分からないもの）のイベントは検査しない。ハンドラの引数を、VBE が作るイベント プロシージャの宣言どおりに（`byref` も含めて）書く。イベント プロシージャはその引数の宣言で生成する。
  * ブックを指定しないプロジェクトでは、コントロールの一覧が無いので、`@on("<名前>.<イベント>")` の `<名前>` が `Worksheet` でも変数（§12.2.2）でもなければコントロールとして扱い、上の「種類の分からないもの」と同じにする。`this.<コントロール名>` は `types/` で宣言する。
* **フォーム コントロール・図形:** ActiveX ではないボタンや図形は、イベントではなく登録したマクロ（`OnAction`）を呼ぶ。シートのファイルで `@on("<図形の名前>.Click")` を付けた関数が、そのマクロから呼ばれる（`export function`（§12.2、§12.4）を直接登録してもよい）。
  ```typescript
  // objects/Sheet1.ras
  @on("ボタン 1.Click")
  function button1Click() {
      this.range("A1").value = now();
  }
  ```
  * コンパイラは、Excel が新しいマクロに付ける名前に倣った名前（名前の文字・数字・`_` に `_click`。`ボタン 1` → `ボタン1_click`。文字で始まらなければ先頭に `Shape`。`_click` は RAS の命名に合わせて小文字で始める）の `Public Sub` をそのシートのモジュールに生成し、そこからハンドラを呼ぶ。複数のハンドラ・再入防止・エラーの表示はシートのイベントと同じ。図形には、このマクロ（`Sheet1.ボタン1_click`）を登録する（シートプレビューでイベントを追加すると登録する）。
  * 名前がシートの ActiveX コントロールでなく、イベントが `Click` なら図形として扱う（図形の一覧はブックから読まない）。リスト・コンボ ボックス（選択）、スピン ボタン・スクロール バー（変更）も `Click`。VBA の名前にならない名前（`ボタン 1`）は、ブックを指定しないプロジェクトでも図形として扱う。ハンドラは引数を受け取らない（`E0612`）。
* **デバッグ実行:** Excel に接続したデバッグ実行（§14.10.3）では、`this.<コントロール名>` は実際のコントロールを操作する。Excel が起こすイベントは受け取れない（§14.10.5）。Excel のないデバッグ実行（§14.10.8）とテストでは、コントロールは使えない（参照するとエラー 438。§14.15 の警告の対象）。

#### 12.2.2 `WithEvents` で受け取るイベント

変数に入れたオブジェクトのイベント（VBA の `WithEvents`）は、その変数の名前を書いた `@on("<変数名>.<イベント>")` で受け取る。`WithEvents` に当たる書き方は無く、`@on` のハンドラがある変数を、コンパイラが `WithEvents` を付けて宣言する。

```typescript
// objects/ThisWorkbook.ras: 開いているすべてのブックのイベントを受け取る
let app: Excel.Application;

@on("Workbook.Open")
function start() {
    app = application;          // 代入した時点から受け取る。null を代入すると止まる
}

@on("app.SheetChange")
function onAnyChange(sh: object, target: Excel.Range) { ... }

@on("app.WorkbookBeforeClose")
function onClose(wb: Excel.Workbook, byref cancel: boolean) { ... }
```

```typescript
// src/watcher.ras: クラスのフィールドでも受け取れる（同じハンドラを複数のオブジェクトに付けるとき）
export class ButtonWatcher {
    private button: MSForms.CommandButton;

    constructor(button: MSForms.CommandButton) { this.button = button; }

    @on("button.Click")
    private clicked() { msgBox(this.button.caption); }
}
```

* **書ける場所:** VBA が `WithEvents` を置けるのはオブジェクト モジュールだけなので、次の変数に限る。
  * シート・`ThisWorkbook` のファイル（§12.2）とフォームのコードビハインド（§14.11.2）の、トップレベルの変数
  * クラスのフィールド（ハンドラはそのクラスのメソッドに付ける）
  * `src/` のファイルのトップレベルの変数（標準モジュールの変数）と、関数の中の変数には書けない（`E0610`。メッセージでクラスか `objects/` のファイルへ移すよう案内する）。
* **変数の条件（`E0615`）:** VBA の `WithEvents` の制限に合わせる。
  * 型は、イベントを持つクラスの型を 1 つだけ書く（`Excel.Application`・`Excel.Workbook`・`Excel.Worksheet`・`Excel.Chart`・`Excel.QueryTable`・`MSForms.CommandButton` などのコントロール）。`object`・`any`・ユニオン型・配列・`Map` は不可。遅延バインディングで出力する型（`Scripting`・`VBScript`、`ras typegen` で生成した型。§15.3）も不可（VBA では `Object` になり、イベントを受け取れない）。
  * `const` は不可（代入して受け取りを始めるため）。`export` は不可。
  * RAS のクラスは、`event` を宣言したクラス（下の「クラスのイベント」）だけが対象になる。ジェネリック クラスは不可。
* **出力:** 変数は `Private WithEvents app As Excel.Application` と宣言し、ハンドラごとに VBE と同じ宣言のイベント プロシージャ（`Private Sub app_SheetChange(ByVal Sh As Object, ByVal Target As Range)`）を生成して、そこからハンドラを呼ぶ。`@on` で名前を書かれた変数は、リネーム（§13.6）の対象外にする。
* **イベントの一覧:** コンパイラが、`Excel.Application`・`Excel.Workbook`・`Excel.Worksheet`・`Excel.Chart`・`Excel.QueryTable` と Microsoft Forms のコントロールのイベント（名前と引数）を持つ。Microsoft Forms のコントロールでは、フォームが起こす `Enter` / `Exit` / `BeforeUpdate` / `AfterUpdate` は受け取れない。これ以外のクラス（`Office` のクラスなど）のイベントは検査せず、ハンドラの引数を VBE が作るイベント プロシージャの宣言どおりに書く（§12.2.1 の「種類の分からないもの」と同じ）。
* 複数のハンドラ・再入防止・エラーの表示・引数の受け取り方は、シートのイベント（§12.2）と同じ。エラー: その名前の変数もコントロールも無い（`E0613`）、その型にないイベント（`E0611`）、引数が多すぎる（`E0612`）、引数の型が合わない（`E0301`）、関数名が生成するイベント プロシージャ名（`app_SheetChange`）と同じ（`E0614`）。
* **名前の重なり:** `@on("<名前>.<イベント>")` の `<名前>` は、`Worksheet` / `Workbook` / `UserForm`（そのファイルのシート・ブック・フォーム）、コントロールの名前、変数の名前の順に探す。これらと同じ名前の変数は宣言できない（`E0651`）。
* **デバッグ実行:** Excel に接続したデバッグ実行では、Excel が起こすイベントは受け取れない（§14.10.5）。Excel のないデバッグ実行とテストでは、変数（クラスのフィールド）がプロジェクトのブック・そのシート・`Application` を指しているとき、§14.10.8 の表のイベントでハンドラを呼ぶ。
  * シートを指す変数にはそのシートのイベント（`Change` など）、ブックを指す変数にはブックのイベント（`SheetChange`・`BeforeSave` など）を起こす。
  * `Application` を指す変数には、プロジェクトのブックのイベントを起こす。ブックの `Sheet…` のイベントは同じ名前で（`SheetChange`）、ブック自身のイベントは `Workbook` を付けた名前で、ブックを先頭の引数にして起こす（`BeforeSave` → `WorkbookBeforeSave(wb, saveAsUI, cancel)`）。
  * 呼ぶ順序は、ファイルに書いたシート・ブックのハンドラ、続いて変数のハンドラ（登録した順）。変数に `null` を代入すると呼ばれなくなる。使われなくなったクラスのインスタンスのハンドラは呼ばれなくなる。
  * コントロール（`MSForms`）を指す変数のハンドラは呼ばない。

**クラスのイベント（`event`）:** クラスに `event 名前(引数);` と書くと、そのクラスのオブジェクトが起こすイベントになる（VBA の `Event`）。イベントは、メソッドと同じ書き方で呼ぶと起きる（VBA の `RaiseEvent`）。受け取る側は、そのクラスの型の変数・フィールドに `@on("<変数名>.<イベント>")` を書く。

```typescript
// src/Bell.ras
export class Bell {
    event Rang(times: int, byref heard: int);

    ring(times: int): int {
        let heard = 0;
        this.Rang(times, heard);     // RaiseEvent Rang(times, heard)
        return heard;                // 受け取った側が byref の引数に入れた値
    }
}

// objects/Sheet1.ras
let doorBell: Bell;

@on("doorBell.Rang")
function onRang(times: int, byref heard: int) { heard += times; }
```

* **宣言:** 本体は書かない。戻り値・`static`・型引数・省略可能な引数・可変長引数・`private` / `protected` は書けない（`E0619`）。`byref` の引数は、ハンドラが値を返すのに使える。
* **起こす:** `this.Rang(...)` のほか、クラスの外から `doorBell.Rang(...)` と呼んでも起きる。ハンドラは、その時点でそのオブジェクトを入れている変数の分だけ、同期的に呼ばれる。受け取る変数が無ければ何も起きない。
* **出力:** クラス モジュールに `Public Event Rang(ByVal times As Long, ByRef heard As Long)` と、イベントを起こすプロシージャ `Public Sub RAS_Raise_Rang(…)`（中身は `RaiseEvent Rang(…)`）を生成する。呼び出しは `RAS_Raise_Rang` の呼び出しになる。受け取る側の変数は `Private WithEvents doorBell As Bell` になり、イベント プロシージャの引数はイベントの宣言どおりになる。
* **Excel なしの実行:** `ras run` / `ras test` でも、同じ規則でハンドラを呼ぶ。
* **VBA の取り込み（§14.7.1）:** クラス モジュールの `Public Event …` は `event …;` に、`RaiseEvent 名前(…)` は `this.名前(…)` になる。 クラスの `Private WithEvents x As …` と `x_イベント` のプロシージャは、フィールドと `@on("x.イベント")` のメソッドになる。

#### 12.2.3 実行時に付けるイベントハンドラ（`on` / `addEventListener`）

`@on` は、ハンドラとイベントの対応をコンパイル時に決める。実行時に決めるとき（フォームのすべてのテキスト ボックスに同じ処理を付ける、条件によって付け外しする、実行時に作ったオブジェクトに付ける）は、オブジェクトの `on` を呼ぶ。DOM の `addEventListener`、jQuery の `on` に当たる。

```typescript
// forms/frmEdit.ras
let edited = 0;

@on("UserForm.Initialize")
function init() {
    this.btnOK.on("Click", () => { this.hide(); });
    this.btnCancel.addEventListener("Click", cancel);       // on と同じ。関数の名前も渡せる

    // コレクション・配列に付ける: イベントを持つコントロールすべてに付く。ハンドラは、先頭の引数でどのコントロールかを受け取る
    this.controls.on("KeyDown", (c, keyCode) => { if (keyCode.value == 27) unload(this); });
    [this.btnOK, this.btnCancel].on("MouseMove", (button) => { button.backColor = rgb(220, 235, 255); });

    // 種類を絞り込んで、すべてのテキスト ボックスに付ける
    for (const c of this.controls) {
        if (c instanceof MSForms.TextBox) {
            c.on("Change", () => {
                edited++;                                    // イベントハンドラはモジュール変数を書き換えられる（§4）
                c.backColor = c.text == "" ? rgb(255, 230, 230) : rgb(255, 255, 255);
            });
        }
    }
    this.txtName.on("KeyDown", (keyCode, shift) => {         // 引数の型はイベントから決まる
        if (keyCode.value == 13) this.btnOK.setFocus();
    });
}

function cancel() {
    unload(this);
}
```

```typescript
// src/watch.ras: シート・ブック・Application、図形
export function start() {
    const l = Sheet1.on("Change", (target) => { status(`変更: ${target.address}`); });
    thisWorkbook.on("BeforeClose", () => confirmClose());    // false を返すと取り消す
    application.on("SheetActivate", (sh) => { console.log(sh.name); });
    l.off();                                                 // 外す

    // 図形・フォーム コントロールのボタン: OnAction にマクロの名前を設定する
    Sheet1.shapes("btnReload").on("Click", reload);
}

function confirmClose(): boolean {
    return msgBox("閉じますか？", vbYesNo) == vbYes;
}

export function reload() {
    Sheet1.calculate();
}
```

* **構文:** `<オブジェクト>.on("<イベント>", <ハンドラ>)`。`addEventListener` は `on` の別名で、動作は同じである。
  * イベントの名前は文字列リテラルで書く（大文字小文字は区別しない）。イベントごとに受け取るクラスを生成するので、実行時に決まる名前は使えない（`E0616`）。
  * ハンドラは、アロー関数、関数型の変数、関数の名前のどれかを書く（`btn.on("Click", ok)`。関数の名前を値として書けるのは、`on` のハンドラだけである）。
  * 型定義に同じ名前のメンバー（`on` / `addEventListener`）を持つホストの型では、そちらが使われる。
* **対象（イベントを持つオブジェクト）:** `@on("<変数名>.<イベント>")`（§12.2.2）で `WithEvents` にできる型の値。
  * `MSForms.CommandButton` などのコントロール（フォームのコントロール、シートの上の ActiveX コントロール（§12.2.1））、`Excel.Application`・`Excel.Workbook`・`Excel.Worksheet`・`Excel.Chart`・`Excel.QueryTable`。`thisWorkbook` とシートのコード名（`Sheet1`）、シート・`ThisWorkbook` のファイルの `this` も対象になる。
  * 使えるイベントは §12.2.2 の「イベントの一覧」と同じ。コントロールでは、フォームが起こす `Enter` / `Exit` / `BeforeUpdate` / `AfterUpdate` と、シートが起こす `GotFocus` / `LostFocus` は受け取れない（`@on("<コントロール名>.<イベント>")` で受け取る）。ないイベントは `E0611`。
  * `MSForms.Control`（`this.controls` の要素）にも付けられる。コントロールの種類は実行時に決まるので、そのイベントを持つ種類のコントロールにだけ付き、持たない種類（`Label` の `Change` など）では何もせず `null` を返す。使えるイベントは、どれかのコントロールが持つもの。ハンドラが受け取れる引数は、そのイベントを持つすべての種類に共通する先頭の部分に限る（`Click` は、`MultiPage` / `TabStrip` だけが `index` を渡すので、引数なし）。
  * フォーム自身のイベントは `@on("UserForm.<イベント>")` で受け取る。イベントの分からないクラス（`Excel.Range`、`Office` のクラスなど）には付けられない（`E0616`）。`object`・`any` の値の `on(…)` は、ほかのメンバーと同じく遅延バインディングの呼び出しになり、イベントハンドラは付かない（変数に型を書くか、`instanceof` で絞り込む）。
* **対象（配列・コレクション）:** 上の型のオブジェクトの配列（`MSForms.TextBox[]`、`Excel.Worksheet[]`、`MSForms.Control[]`）と、それを要素とするホストのコレクション（`this.controls`、`book.worksheets`、`ws.shapes`）。すべてのメンバーに付ける（`MSForms.Control` のメンバーは、イベントを持つものだけ）。
  * ハンドラは、**先頭の引数でそのメンバーを受け取り**、続けてイベントの引数を受け取る（`this.controls.on("KeyDown", (c, keyCode, shift) => …)`）。どちらも後ろから省略できる。`OnAction` のマクロは引数を受け取らない。
  * 戻り値は無い（`void`）。個別に外すときは、`for...of` でメンバーごとに `on` を呼んで戻り値を取っておく。フォームのコードビハインドで付けたものは、フォームが閉じると外れる。
  * 付くのは、呼んだ時点のメンバーである。後から足したコントロール・シートには付かない。
* **対象（`OnAction` を持つオブジェクト）:** `Excel.Shape` のように `onAction` プロパティを持つ型の値（図形、フォーム コントロールのボタン）。イベントは `Click` だけで、ハンドラには**マクロにできる関数の名前**を書く（`src/` か `objects/` のファイルの、引数も戻り値もない `export function`、または `@macro` を付けた関数。§12.4）。アロー関数・関数型の変数・フォームの関数は書けない（`E0617`）。Excel はマクロの名前をブックに保存するためである。戻り値は無い（`void`）。外すには `onAction = ""` を代入する。
* **ハンドラの引数:** イベントの引数を先頭から順に受け取り、省略できる（`@on` と同じ）。アロー関数の引数の型は、イベントの引数から決まる（`Integer` は `short`、`Range` は `Excel.Range`、`MSForms.ReturnBoolean` はそのまま）。引数が多すぎるとエラー（`E0612`）。`byref` の引数は書けない。
* **取り消し:** `Cancel As Boolean` を `ByRef` で受け取るイベント（`Workbook.BeforeClose`・`Worksheet.BeforeDoubleClick` など Excel のイベント）は、ハンドラが `false` を返すと取り消す（`Cancel = True`。jQuery と同じ）。`false` 以外の値を返したとき・値を返さないときは、何もしない。`MSForms.ReturnBoolean` を受け取るイベント（コントロールの `DblClick` など）は、`@on` と同じく `cancel.value = true` で取り消す。
* **戻り値:** 付けたハンドラを表す `RAS_Listener`。`off()` で外す（外したあとは呼ばれない。何度呼んでもよい）。
* **いつまで呼ばれるか:**
  * **フォームのコードビハインドで付けたもの**（対象がそのフォームのコントロールでなくても）は、そのフォームが閉じる（`Terminate`）ときに外れる。次にフォームを読み込むと `Initialize` がまた呼ばれるので、そこで付け直す。
  * **それ以外で付けたもの**は、`off()` を呼ぶか、VBA プロジェクトの状態がリセットされるまで呼ばれる（リセットで変数が消えるのと同じく、付けたハンドラも消える）。ブックを開いている間ずっと受け取るものは、`@on("Workbook.Open")` のハンドラか `@init` の関数で付ける（§12.3）。
  * 同じオブジェクトの同じイベントに、いくつでも付けられる。同じハンドラを 2 回付けると、2 回呼ばれる。
  * `OnAction` はブックに保存されるので、ブックを開き直しても残る。
* **呼ばれる順序・再入・エラー:** デバッグ実行とテストでは、`@on` のハンドラの後に、`on` で付けたハンドラを付けた順に呼ぶ。Excel では、イベントを起こすオブジェクトが決める（通常は接続した順だが、保証されない）。ハンドラの実行中に、そのハンドラ自身が起こした同じイベントは無視する（付けたハンドラごと）。捕捉されなかったエラーは、`@on` と同じく RAS のエラーダイアログで表示する。
* **`@on` との使い分け:** フォーム・シートの決まったコントロールのイベントは `@on` で書く（宣言なので付け忘れ・外し忘れが無く、クラスも生成しない）。`on` は、対象やイベントが実行時に決まるときに使う。
* **出力:** 使われた「クラスとイベント」の組ごとに、クラス モジュール `RAS_On_<クラス>_<イベント>`（31 文字を超える名前は、後ろをハッシュに置き換える）を 1 つ生成する。ハンドラは、エスケープするアロー関数（§4.3）と同じクラス（`RAS_Lambda_…`、メソッド `Apply`）のオブジェクトとして渡す（関数の名前を書いたときは、その関数を呼ぶだけのクラスを生成する。「クラスに変換されるため遅い」のヒント `I0641` は出さない）。ランタイム（`RAS_Listen`）が、付けたハンドラを `Collection` に持って生かしておく。フォームのコードで付けたものは、コンパイラが足す `UserForm_Terminate` の `RAS_UnlistenOwner Me` で外す。

  ```vb
  ' forms/frmEdit.ras の init（抜粋）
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

  * 受け取る引数の数が違うハンドラが同じ「クラスとイベント」にあるときは、イベント プロシージャの中で `Select Case ras_argc` で呼び分ける。
  * `Cancel` を `ByRef` で受け取るイベントでは、`If RAS_Cancels(ras_handler.Apply(…)) Then Cancel = True` と呼ぶ。
  * `MSForms.Control` と配列・コレクションでは、対象のクラスが実行時に決まる。イベントごとに、`TypeName` でリスナーのクラスを選ぶ `RAS_OnAny_<イベント>` と、メンバーを列挙してそれを呼ぶ `RAS_OnEach_<イベント>` を、標準モジュール `RAS_Events` に生成する（`TypeOf … Is` は使わない。`CheckBox`・`OptionButton`・`ToggleButton` はインターフェイスを共有していて区別できない）。メンバーを受け取るハンドラは、`ras_argc` に 256 を足して区別し、`ras_handler.Apply ras_target, KeyCode` のように呼ぶ。

    ```vb
    ' フォーム:  RAS_OnEach_KeyDown Me.Controls, ras_t1, 257&, Me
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
  * `OnAction` は `shape.OnAction = RAS_MacroName("Report.reload")` と出力する（配列・コレクションでは `RAS_OnActionEach shapes, RAS_MacroName(…)`）。`RAS_MacroName` は、アクティブなブックがどれでも呼べるように、ブック名を付けた名前（`'Book.xlsm'!Report.reload`）を返す。
* **デバッグ実行・テスト:** フォームのデバッグ実行（§14.10.7）では、フォームのコントロールに付けたハンドラを、`@on` のハンドラと同じきっかけで呼ぶ。Excel のないデバッグ実行（§14.10.8）とテストでは、プロジェクトのブック・そのシート・`Application` に付けたハンドラを、§12.2.2 の変数のハンドラと同じ規則で呼ぶ。Excel に接続したデバッグ実行では、Excel が起こすイベントは受け取れない（§14.10.5）。`OnAction` には、ブック名を付けない名前（`Report.reload`）を設定する。

### 12.3 初期化の保証（`@init`）

`@init` 関数は「VBA プロジェクトの状態ごとに、確実に1回だけ」実行される。

`Workbook_Open` だけに初期化を書くと、次のケースで初期化されないか失敗する:

* マクロ無効状態・保護ビューで開かれ、後から「コンテンツの有効化」「編集を有効にする」を押した場合の環境差・タイミング差（ウィンドウ未準備で `ActiveWindow` 等が使えない等）
* 他のマクロのエラーで `Application.EnableEvents = False` が残っている
* Shift キーを押しながら開いた、別ブックの VBA から `Workbooks.Open` された（`Auto_Open` は呼ばれない）
* VBE でのコード編集・未捕捉エラー・`End` による**状態リセット**でグローバル変数（リボンの `IRibbonUI` 参照等）が消えた

RAS は以下のすべての経路から `RAS_EnsureInit` を呼び、初期化済みフラグで1回に制限する。

1. `Workbook_Open`。その場で初期化し、`@on("Workbook.Open")` のハンドラを呼ぶ。ただし、ブックが保護ビューから出るところ（「編集を有効にする」）なら、次の `Workbook_Activate` / `Workbook_WindowActivate` まで遅らせる。このときの `Workbook_Open` は保護ビューのブックが閉じる前に起き、オブジェクト モデルの呼び出し（`Range.Select` など）がエラー 1004 になるため（Microsoft「Object Model calls may fail from WorkbookOpen event when exiting Protected View」の回避策と同じ。保護ビューにあるかは `Application.ProtectedViewWindows` で調べる）。`Application.OnTime` での遅延は使わない: 予約した呼び出しの前にブックが閉じられると、Excel は呼び出すためにブックを開き直し（マクロの中で開いてすぐ閉じた場合など）、閉じる途中のイベントからは予約を取り消せない
2. `Auto_Open`
3. `Workbook_Activate` / `Workbook_WindowActivate`（1 で遅らせたハンドラもここで呼ぶ）
4. すべてのマクロ入口（`@macro` / `export` された引数なし Sub、ボタン・リボンのコールバック）の先頭
5. リボンの `onLoad` コールバック

`Workbook_Open` / `Workbook_Activate` / `Workbook_WindowActivate` からの呼び出しは、コンパイラが `ThisWorkbook` のモジュールに足す定型コードである（§12.1.1）。`objects/ThisWorkbook.ras` が無い（コードが無い）プロジェクトでも、`ThisWorkbook` に書き込む。

初期化処理の中で `EnableEvents` が `False` で残っていれば警告ログを出して `True` に戻す（`ras.toml` で無効化可能）。

### 12.4 マクロ入口の自動ラップ

ユーザーから直接呼ばれうる関数（マクロ入口）には自動的に以下を付与する。

* `RAS_EnsureInit` 呼び出し
* 再入防止（`RAS_Busy`、§10.4.5）と `Application.EnableCancelKey = xlErrorHandler` の設定
* 最上位エラーハンドラ: アプリケーション状態の復元（§10.2）→ RAS ソース位置付きのエラーダイアログ表示（`@silent` で抑止、`@onError(handler)` で差し替え）

#### 12.4.1 呼び出し元がエラーを受け取る（非対話の実行）

スクリプトや別の Excel から `Application.Run` でマクロを呼ぶと、捕捉されなかったエラーのダイアログ（上の最上位エラーハンドラ・イベントのハンドラ。§12.2）が出ている間、`Application.Run` は戻らない（応答する人がいなければ止まったままになる）。そこで、マクロ入口のあるブックのランタイムには、呼び出し元が `Application.Run` で呼べる次のプロシージャを入れる。

| プロシージャ | 動作 |
|---|---|
| `RAS_ErrorDialogs(show As Boolean)` | `False` にすると、その Excel では RAS のエラーのダイアログを出さない（`@silent` をすべてのマクロ入口・イベントに付けたのと同じ）。`True` で元に戻す。Excel を閉じる（VBA がリセットされる）まで続く |
| `RAS_LastError() As Variant` | 最上位エラーハンドラ・イベントのハンドラに届いた最後のエラーを `Array(番号, 説明, マクロ名・イベント名, .ras のファイル, 行)` で返す（ダイアログを出したか・`@silent` か・`@onError` かによらず記録する）。無ければ `Empty`。読むと消える |

```powershell
$xl.Run("'チェッカー.xlsm'!RAS_ErrorDialogs", $false)
$xl.Run("'チェッカー.xlsm'!Batch.runBatch", $folder)   # エラーでもダイアログを出さずに戻る
$e = $xl.Run("'チェッカー.xlsm'!RAS_LastError")       # 止まった場所（.ras のファイルと行）
```

* `.ras` のファイルと行は、`[build] erl = true`（§15）のときだけ入る。
* VBA 自体のエラー（コンパイル エラー、RAS の最上位エラーハンドラの外で起きたエラー）のダイアログは対象外（`ras excel run` が扱う。§14.17）。

### 12.5 リボン（`@ribbon`）

ブックのリボンは、プロジェクト直下の `ribbon.xml`（Office の Custom UI の XML）に書き、コールバックは `src/` のモジュールの関数に `@ribbon` を付けて書く。

```xml
<!-- ribbon.xml -->
<customUI xmlns="http://schemas.microsoft.com/office/2009/07/customui" onLoad="onLoad">
  <ribbon><tabs><tab id="rasTab" label="集計">
    <group id="main" label="処理">
      <button id="run" label="実行" size="large" imageMso="HappyFace" onAction="run"/>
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
    ribbonUI().invalidateControl("detail");   // getLabel を呼び直させる
}

@ribbon
function getLabel(control: Office.IRibbonControl): string {
    return detail ? "詳細: オン" : "詳細: オフ";
}
```

* **コールバック:** `@ribbon` の関数は、Excel がリボンの XML に書かれた名前で呼ぶ `Public` のプロシージャになる（`src/` の標準モジュールにだけ書ける。§12.2 の `E0650`、§14.11 の `E0632`）。引数は Office のコールバックの形のとおりに書く（`onAction` のボタンは `(control: Office.IRibbonControl)`、トグル ボタン・チェック ボックスは `(control, pressed: boolean)`、`onLoad` は `(ribbon: Office.IRibbonUI)`）。XML には関数名をそのまま書く（`onAction="run"`。`モジュール名.関数名` でもよい）。
* **値を返すコールバック:** `getLabel`・`getEnabled`・`getPressed`・`getImage`・`getItemCount`・`loadImage` など、Office が最後の `ByRef` の引数（`returnedVal`）で値を受け取るコールバックは、戻り値で返す。RAS は関数を `RAS_Rb_<名前>` の名前で生成し、Excel が呼ぶ `Public Sub <名前>(引数…, ByRef returnedVal)` を足す。RAS のコードから呼ぶときは、普通の関数として呼べる。
* **マクロ入口のラップ:** コールバックは §12.4 のマクロ入口と同じくラップする（`RAS_EnsureInit`・最上位エラーハンドラ。`@silent` / `@onError` も使える）。値を返すコールバックと `onLoad` は、マクロの実行中にも Excel が呼ぶため、`@reentrant` と同じく再入防止をしない。引数を取るので、Excel のマクロの一覧には出ない。
* **`IRibbonUI` の保存と復元:** `Office.IRibbonUI` の引数を取る `@ribbon` の関数（`onLoad`）は、受け取った参照を変数と、ブックの非表示の名前 `RAS_RibbonPtr`（`ObjPtr` のアドレス）に保存する（ブックの `Saved` は変えない）。`ribbonUI()` はそれを返し、VBA プロジェクトのリセット（§12.3）で変数が消えたときは、名前のアドレスから `CopyMemory` で復元する（§11 の 32/64bit 両対応の宣言を使う）。`onLoad` がまだ呼ばれていなければ `null`。Excel のないデバッグ実行・テスト（§14.10）では常に `null`（RAS on web（§14.10.11）はリボンを描いて `onLoad` を呼ぶので、その後はそれに渡した `IRibbonUI` を返す）。
* **書けないもの（`E0163`）:** `@ribbon` と `@macro`・`@on`・`@init`・`@udf` を一緒に付けること、ジェネリック関数、`byref`・`...`・`this` の引数。
* **ブックへの書き込み:** `ras pack` が `ribbon.xml` をブックの Custom UI のパートに書く（名前空間が `http://schemas.microsoft.com/office/2009/07/customui` なら Office 2010 以降の `customUI/customUI14.xml`、`…/2006/01/customui` なら Office 2007 の `customUI/customUI.xml`。もう一方の版のリボンは消す）。ブックが同じ内容を持っていれば書かない。ルートの要素が `customUI` でなければエラー。XML が名前を挙げるコールバック（`onLoad`・`onAction`・`onChange`・`loadImage`・`get…`）が `@ribbon` の関数に無いとき、値を返すかどうかが食い違うときは警告する（`vba` ブロック（§14.7.4）に書いたプロシージャも警告になる）。`ribbon.xml` が無ければ、ブックのリボンは変えない（リボンを消すときは、Excel の外のエディターで消す）。同期（`ras sync` / `ras watch`）は、Excel で開いているブックのリボンを変えられないため書かない。
* **取り出し:** `ras unpack` は、プロジェクトに `ribbon.xml` が無ければ、ブックのリボンを `ribbon.xml` に取り出す。あって内容が違えば警告する。
* カスタムの画像（`image` 属性とその画像のパート）は扱わない。`imageMso` の組み込みの画像か、`getImage` / `loadImage` で `loadPicture` の画像（`object`）を返す。

---

## 13. VBA の罠の自動回避

以下はユーザーが意識しなくてもコンパイラ・ランタイムが自動で回避する。

### 13.1 宣言・初期化

* **ループ内の `Dim` は再初期化されない:** VBA の `Dim` はプロシージャ単位で1回しか初期化されない。RAS は全宣言をプロシージャ先頭に巻き上げ、RAS 上の宣言位置で明示的に初期化値（`0`, `""`, `Nothing`, `Erase` 等）を代入する。
* **`Dim a, b As Long` で `a` が `Variant` になる:** 1行1変数で出力する。
* **`Dim x As New Foo` の自動インスタンス化:** 使用しない。`new Foo()` は常に `Set x = New Foo` に変換する。
* **ブロックスコープ:** RAS のブロックスコープ変数で名前が重複する場合は、出力時にリネームする（`x`, `x_2`）。

### 13.2 演算・評価

* **`And` / `Or` は短絡評価しない:** `&&` / `||` はネストした `If` と一時変数に変換する。
* **`IIf` は両辺を評価する:** 三項演算子は `If` 文に変換し `IIf` は使わない。
* **整数リテラルの型:** VBA は小さい整数リテラルを `Integer` とみなすため `300 * 200` が溢れる。数値リテラルには常に型サフィックスを付与する（§2.2）。`short` 同士の演算は `int` に昇格させる（§2.3）。
* **`True = -1`:** `b as int` 等の boolean の数値化は `-CLng(b)` に変換して `1` / `0` にする（C# の `b ? 1 : 0` と同じ値）。
* **`Mod` は実数を丸めてから計算する:** `%` はオペランドが整数型なら `Mod`、それ以外はランタイム `RAS_FMod`（§2.3）。
* **`Round` は銀行丸め:** `Math.round` は 0 から遠い方向への四捨五入（`MidpointRounding.AwayFromZero` 相当）のランタイム関数に変換する。`Math.bankersRound` で VBA 準拠（偶数丸め）も選べる。
* **`/` と `\`:** 整数同士の `/` は `\`、それ以外は `/` に変換する（§2.3）。VBA の `\` は実数オペランドを銀行丸めしてから割るため、実数を含む整数除算は出力しない。
* **`==` / `===`:** オブジェクトなら `Is`、それ以外は `=`。`null` / `undefined` との比較はオブジェクト型なら `Is Nothing`、`any` なら `RAS_IsNullish`（`IsEmpty`, `IsNull`, `Is Nothing` を判定）。
* **既定メンバの暗黙呼び出し:** `rng` を値として使う場合も `.Value` を明示出力する。

### 13.3 文字列・配列・コレクション

* **文字列は RAS で 0 始まり:** `s.substring(i, j)`, `s[i]`, `s.indexOf(x)` は `Mid$`, `InStr` の 1 始まりに自動補正する。
* **配列は常に 0 始まり:** `Option Base` に依存しないよう、配列生成は常に下限を明示（`ReDim a(0 To n - 1)`）する。例外は、手書きの VBA と同じ添字で扱うために `any` に入れた配列（`redim(a, 1, n)` で作った配列、複数セルの `range.value`）だけで、その添字は VBA のまま（§4.6）。
* **空配列に `UBound` でエラー:** `arr.length` はランタイム `RAS_Len`（未割り当て・`Erase` 済みでも 0 を返す）に変換する。`For` 変換時は長さ 0 のガードを付ける。
* **`ReDim Preserve` の O(n²):** ループ内の `push` は容量倍増方式に変換する（非公開の容量変数を持ち、ループ後に実サイズへ切り詰める）。
* **`Collection` は 1 始まり:** RAS の `Collection` ラッパは 0 始まりで添字を補正する。
* **`Scripting.Dictionary`:** 遅延バインディング（`CreateObject`）で生成し、参照設定に依存しない。`Map<K, V>` 型として提供する。
* **`WorksheetFunction.Match` 等が見つからないとき実行時エラー:** RAS の `Excel.match()` 等は `Application.Match` を用い、エラー値を `null` に変換して返す。
* **セルのエラー値を比較すると実行時エラー:** `#N/A` などのエラー値（`Variant` の `vbError`）を `=` や `<` で比較したり、演算・型変換したりすると、VBA は実行時エラー 13（型が一致しません）になる。値がエラー値のときだけ起きるので、テストで見つけにくい。RAS はそうした値を型 `cellValue` で表し、確かめずに使っている箇所を警告する（`W0313`、§2.6.6）。`Excel.errorToNull(v)`（ランタイム `RAS_ErrorToNull`）は、エラー値を `null`（`Empty`）にして返し、ほかの値はそのまま返す。配列（2 次元配列・配列の配列を含む）なら、エラー値の要素を `null` にした写しを返す（`Excel.errorToNull(ws.range("A1:C9").toArray())`）。変数への代入（`const rows = Excel.errorToNull(...)`、`x = Excel.errorToNull(...)`）では、代入でできる写しの中をそのまま書き換える（`rows = RAS_Read2D(...)` の後に `RAS_ErrorToNullInPlace rows`）ため、配列のコピーは増えない。既定値は `??` で付ける（`Excel.errorToNull(v) ?? ""`）。戻り値の型は引数の型の `cellValue` を `any` にしたもの（`cellValue` → `any`、`cellValue[][]` → `any[][]`）。ユニオン型の `==`（`RAS_UnionEq`）は、エラー値を別の種類の値として扱い、エラー値どうしはエラー番号で比べる（§2.6.2）。
* **`Range.Find` の設定持ち越し:** `find()` ラッパはすべての引数（`LookAt`, `LookIn`, `MatchCase` 等）を毎回明示する。

### 13.4 シート・Range の参照

* **非修飾の `cells` / `range`:** VBA の `ws.Range(Cells(1, 1), Cells(2, 2))` の内側 `Cells` は ActiveSheet を指してエラーになる。RAS では `ws.range(...)` の引数内の非修飾 `cells` / `range` を `ws` で自動修飾する。それ以外の非修飾使用は警告。
* **シートの参照:** 名前文字列（`worksheets("Sheet1")`）よりコード名を推奨し、コード名は型付きで補完される。`worksheets(...)` の結果は `Excel.Worksheet` として扱う（タイプ ライブラリ上は `Object`。§4.4）。
* **シートのファイルの中:** VBA のシートモジュールでは修飾なしの `Range` がそのシートを指すが、RAS では `objects/Sheet1.ras` の中でも修飾なしの `range` / `cells` は警告とし、`this.range(...)` と書く（§12.2）。手書き VBA の取り込み（§14.7.1）は `this.` を付けて変換する。
* **シートの名前の部分一致（`W0316`）:** シートの名前（`Worksheet` / `Chart` の `name`、それで初期化したローカル変数）を、`inStr` / `inStrRev`、`includes` / `indexOf` / `lastIndexOf` / `startsWith` / `endsWith`、`*` で始まるか終わる `like` のパターン、`^…$` で囲んでいない正規表現リテラル（`test` / `execute`。リテラルで初期化したローカル変数も）の文字列リテラルで探す箇所を警告する。名前の一部が同じほかのシート（「照明」に対する「照明制御」）にも一致し、どちらを選ぶかがシートの並びで決まるため。メッセージで名前全体の比較（`ws.name == "照明"`）を示す。ブックのシートの名前が分かるとき（`ras.toml` の `workbook` を読めたとき）は、パターンに一致するシートが 2 つ以上あれば、そのシートを示す（正規表現は特別な文字のないものだけ）。テストファイルでは警告しない。
* **`lookAt` のない `Range.find`（`W0317`）:** `lookAt` を省くと前回の検索の設定（既定は部分一致 `xlPart`）で探すため、「数量」で「数量単位」のセルも見つかる。探す値が `*` を含まない文字列リテラルで、`lookAt` を名前付き引数でも 4 番目の引数でも与えていない `Range.find` を警告する。メッセージで `lookAt: xlWhole` と、見出しを探す `ws.find("…")`（§9.4）を示す。

### 13.5 制御構文

* **`continue` が無い:** `GoTo RAS_Continue_N` に変換する。
* **多重ループの `break label`:** `Exit For` は1段しか抜けられないため `GoTo` に変換する。
* **`switch` のフォールスルー:** `Select Case` に変換し、フォールスルーのある `case` は `GoTo` で表現する。`case` の比較は `===` 意味論。

### 13.6 識別子

* **大文字小文字の非区別:** VBA は大小を区別せず、VBE が宣言時の大小で全モジュールを書き換える（`Value` を変数名にすると `.value` が全部書き換わる等）。RAS は大小のみ異なる識別子をエラーにする。また VBA 組み込みメンバ名（`Value`, `Name`, `Count`, `Item` 等）や同梱の型定義のグローバル（`Range`, `Workbooks`, `Left` 等）とローカル変数名が衝突する場合は自動リネームする（`value` → `value_`、`const range = ws.range("A1")` → `range_`）。
* **ホストの名前の綴り:** RAS のソースでは camelCase（`ws.cells`）、生成する VBA ではタイプ ライブラリの綴り（`ws.Cells`）を使う（§15.3.1）。
* **予約語・組み込み関数名との衝突:** `Date`, `Name`, `Type`, `Error`, `Len` 等と同名の識別子は自動リネームする。モジュールの関数・変数が VBA の関数（`Left`, `Trim`, `Format`, `Replace` 等）と同名の場合も、末尾に `_` を付ける（`function left()` → `left_`。マクロの名前も `left_` になる）。そのままでは VBA の関数がプロジェクト全体で隠され、`Left$(s, 1)` のような呼び出しがコンパイル エラーになるため。クラスのメンバーは対象外。`RAS_` で始まるモジュールの関数・変数も同じく `_` を付ける（`function RAS_Len()` → `RAS_Len_`）。ランタイムの公開プロシージャと同じ名前になると、その呼び出しがすべて「名前が適切ではありません」のコンパイル エラーになるため。
* **公開名の衝突:** 複数モジュールで同名の `Public` 関数がある場合、呼び出しを常に `モジュール名.関数名` で修飾して出力する。
* **モジュール名を隠す名前:** `モジュール名.関数名` の `モジュール名` は、そこで同じ名前（大文字小文字を区別しない）のメンバー・変数・引数があるとそれを指す（フィールド `text` のあるクラスで `Text.splitBy` と書くと、`text` の `splitBy` になり、コンパイル エラー）。シート・`ThisWorkbook`・フォームのモジュールでは、そのオブジェクトのメンバー（Excel の `Worksheet`・`Workbook`、フォームのメンバー。型定義に無いものも含む）とコントロールの名前も同じ（`src/shapes.ras` の標準モジュール `Shapes` は、シートのモジュールでは `Me.Shapes` になり、実行時エラー 438）。そのときは修飾を付けずに `関数名` と書く。関数名もそこで隠れているか、ほかのモジュールに同じ名前があって決まらないときはエラー（`E0644`）。
* **文字列で指定される名前:** `Application.Run "name"`, `OnTime`, リボンコールバック、`@on` で生成されるハンドラ名は、存在確認を行い、リネーム・インライン除去の対象外にする。

### 13.7 文字コード

* VBE のコードモジュールはシステムのコードページ（日本語環境では CP932）で保存される。コードページで表せない文字は `?` に化ける。RAS は文字列リテラル中の表現不能文字を `ChrW(&H...)` の連結に、コメント中の表現不能文字を `\u{...}` 表記に自動変換する。CP932 が別の文字として保存する文字（`−` U+2212 は `－` U+FF0D、`〜` U+301C は `～` U+FF5E、`‖` は `∥`、`¢` `£` `¬` は全角）は、Excel が読み戻す文字で出力する（ドリフトの判定（§14.7）が保存されたコードと合うように）。
* 出力のターゲットコードページは `ras.toml` の `target.codepage`（既定 `932`）で指定する。
* `build/` の `.bas` / `.cls` は target のコードページ・CRLF で出力する。VBE の「ファイルのインポート」はファイルを**実行中の Windows の ANSI コードページ**（`GetACP()`）で読み、`VBA プロジェクトのコードページ`を見ないため、`target.codepage` と異なるロケールの PC で手動インポートすると文字化けする。また改行が LF のみの `.cls` は、VBE がクラスではなく標準モジュールとして取り込む。手動インポートではなく `ras pack` を使う（オフライン書き込みはプロジェクトのコードページを明示するので、この問題は起きない）。

### 13.8 VBA の構造上の制限

* **1プロシージャ 64KB 制限:** VBA はプロシージャごとに、コンパイルした結果を 64KB までにする（超えると Excel でのコンパイルが「プロシージャが大きすぎます」で止まる）。コンパイルした結果の大きさは Excel でコンパイルするまで分からず、64bit の Office では 32bit より大きくなるため、生成した VBA の大きさで見積もる。大きさは、プロシージャの各行のバイト数（コードページでの大きさ。ASCII 以外の文字は 2 バイト）の合計で、インデントとコメントだけの行は数えない。
  * インライン展開は、1 つのプロシージャで展開した分が 24,000 バイトを超えると打ち切る（§8.2）。
  * 30,000 バイトを超えると警告 `W0903`、60,000 バイトを超えるとエラー `E0903`。`ras build`・`ras check` など VBA を生成するコマンドすべてで出る。診断はプロシージャになった RAS の関数を指し、インライン展開が大きさの 4 分の 1 以上を占めるときは、展開した関数ごとの回数と大きさ（大きい順に 3 つ）を示して `noinline` を勧める。
* **行継続 `_` の 24 個制限:** 長い式は一時変数に分割する。
* **1行 1023 文字制限:** 長い文字列リテラルは連結に分割する。
* **生成した VBA の検査:** `ras build`（`check`・`pack` など、VBA を生成するコマンドすべて）は、生成したモジュールを 32bit と 64bit の Office の条件（`VBA7` が真、`Win64` が偽と真。`#If` / `#ElseIf` / `#Else` を解決する）で検査する。ブロック（`Sub` / `Function` / `Property`、`If`、`For`、`Do`、`While`、`Select Case`、`With`、`Type`、`Enum`）の対応、モジュールとプロシージャでの名前の二重の宣言（`Property Get` と `Let` / `Set` は同じ名前でよい）、行ごとの文字列リテラルと括弧の対応、64bit での `Declare` の `PtrSafe`、1 行 1023 文字と行継続 24 個を確かめ、問題はコンパイラの不具合としてエラー `E0904` にする（モジュールごとに 5 件まで）。式の文法そのものは検査しない。
* **ローカル変数の上限:** 巻き上げと展開で増えた一時変数は型ごとに再利用する（生存区間が重ならないもの）。
* **クラスの公開の配列フィールド:** VBA のクラス モジュールは配列を `Public` にできず、公開のフィールドは外から見るとプロパティなので、`obj.items` を通した変更は写しに対して行われる（`ReDim Preserve obj.items(…)` はコンパイル エラー、`obj.items(0) = 1` は何も変えない、`byref` の引数に渡したフィールドは書き戻されない）。RAS は公開の配列フィールド（`any[]` も）を非公開の変数 `f_<名前>` に持ち、次のプロパティを生成する: 配列全体の `<名前>`（Get / Let。`Variant`）、要素の `RAS_<名前>(i[, j])`（Get / Let / Set）、長さの `RAS_Len_<名前>`。クラスの外からの使い方は次のように出力する（クラスの中では `f_<名前>` を直接使う）。
  * 要素の読み書き（`b.items[0] = 1`、`b.items[i]`）・長さ（`b.items.length`）: 要素・長さのプロパティ（`b.RAS_items(0) = 1&`、`b.RAS_Len_items`）。
  * 配列を変える操作（`push` / `pop` の `ReDim Preserve`、`clear()` の `Erase`）・配列を手続きに渡す（`b.items.sort()` の `RAS_Sort`、`byref` の引数、型の付いた配列の引数）: ローカルの写しに対して行い、終わったら書き戻す（`t = b.items` … `b.items = t`）。そのため、ループの中でクラスの外から `push` すると、要素の数に比例する時間が毎回かかる。たくさん足すときは、クラスのメソッドで足す（メソッドの中では写しを作らない）。
  * `byref` の引数に渡した要素・公開のフィールド（`inc(b.items[0])`、`inc(b.count)`）: ローカルの変数に入れて渡し、呼び出しの後に書き戻す。
  * それ以外（`const xs = b.items`、`for (const x of b.items)`）: 配列全体のプロパティ（写し）。

---

## 14. Excel との同期（ライブ同期／オフライン書き込み）

### 14.1 目的と方針

* Excel が起動中でも、`.ras` の保存から数百ミリ秒以内に対象ブックの VBA プロジェクトへ反映する。
* 従来の「ファイルにエクスポート → `VBComponents.Import`」方式はディスク I/O と1モジュールごとの COM 呼び出しで遅いため、**共有メモリ（メモリマップドファイル）で一括転送し、Excel 内のアドインが VBA 側から直接コードモジュールを書き換える**方式を採る。

### 14.2 構成要素

> **実装メモ（現行版）:** 現行の実装は RASBridge と共有メモリを使わず、ras（`ras sync` / `ras watch` / LSP サーバの同期スレッド）が COM 経由で VBE のオブジェクト モデル（`VBComponents`、`CodeModule`）を直接操作する。接続（§14.3 の 1）、適用規則（§14.6）、ドリフトの扱い（§14.7）は本節以降の記述どおりで、「Bridge」を「ras の同期スレッド」と読み替える。共有メモリによる転送（§14.4）と Bridge 側のポーリング（§14.5）は、同じ規則の高速化として後から追加する。

* **`ras watch`（または LSP サーバ内の同期スレッド）:** 変更を検出してインクリメンタルビルドし、差分を共有メモリに書き込む。
* **RASBridge.xlam:** `ras setup` でインストールする Excel アドイン（RAS 自身で記述・ビルドする）。共有メモリを読み、`VBProject` を書き換え、結果を共有メモリに書き戻す。
* **前提:** 「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」が有効であること。`ras setup` がユーザー同意の上で設定する。 現行版の `ras setup` は §14.9.6。

### 14.3 接続

1. `ras.toml` の `workbook` に指定されたブック（フルパス）を、COM の ROT（Running Object Table）から実行中の Excel インスタンスを列挙して探す。複数インスタンスにも対応する。
2. 見つかった場合、共有メモリ `Local\RAS.<workspaceId>`（`workspaceId` はブックのフルパスとランダムなセッショントークンから生成）を作成し、COM 経由で `Application.Run "RASBridge.xlam!RAS_Connect", <名前>, <トークン>` を呼ぶ。
3. ブックが開かれていない場合: `ras watch` は待機し、ブックが開かれた時点で接続する（RASBridge の `Application.WorkbookOpen` イベントから通知）。`ras pack` はファイルへ直接書き込む（§14.9）。

### 14.4 共有メモリのレイアウト

```
Offset  Size  内容
0       4     magic "RAS1"
4       4     protocol version
8       8     書き込み側シーケンス番号（ras が増やす）
16      8     確認済みシーケンス番号（Bridge が増やす）
24      4     状態（0=空, 1=送信済み, 2=適用中, 3=完了, 4=失敗）
28      4     ペイロード長（バイト）
32      ...   ペイロード
```

* 既定サイズ 64MB（`ras.toml` で変更可）。
* ペイロードは UTF-16LE。VBA 側は `OpenFileMappingW` / `MapViewOfFile` / `RtlMoveMemory` で、`Space$(n)` で確保した `String` の `StrPtr` 領域へ直接コピーするため、文字列変換コストがほぼゼロになる。
* ペイロードはモジュール単位のレコード列: `{操作(作成/更新/削除), モジュール種別, モジュール名, 内容ハッシュ, 本文}`。

### 14.5 通知方式

* **プッシュ（主）:** ras が書き込み後、COM で `Application.Run "RASBridge.xlam!RAS_Pull"` を呼ぶ。Excel がセル編集中・モーダルダイアログ表示中で呼び出しが拒否された場合（`RPC_E_CALL_REJECTED` 等）は指数バックオフで再試行する。
* **ポーリング（従）:** Bridge は `Application.OnTime` で1秒ごとにシーケンス番号だけを確認し、プッシュが失敗し続けた場合も取りこぼさない。
* COM 経由で送るのは短い通知のみで、コード本体は必ず共有メモリ経由で渡す。
* `Application.Run` に渡すマクロ名は、必ず `'<ブック名>'!<プロシージャ>` の形でブック名を付ける（ブック名中の `'` は `''` に重ねる）。付けないと、別のブックがアクティブなときにエラー 1004 になる。
* `Application.Run` はモーダルダイアログが出ている間は戻らない。呼び出し側は §14.10.6 のダイアログ監視を必ず併用し、ダイアログの内容を報告する。

### 14.6 Bridge による適用処理

* **標準モジュール・既存クラスモジュール:** `CodeModule.DeleteLines 1, CountOfLines` → `CodeModule.AddFromString 本文`。`VBComponents.Remove` → `Import` は使わない（`Remove` はマクロ終了まで遅延されるため、同名で再作成すると `Module11` のような別名になる罠がある）。
* **新規モジュールも必ず全行を削除してから書く:** VBE のオプション「変数の宣言を強制する」が有効な PC では、`VBComponents.Add` で作ったモジュールに最初から `Option Explicit` が 1 行入っている（無効な PC では空）。そのまま `AddFromString` すると生成コード側の `Option Explicit` と重複してコンパイル エラーになるため、新規・既存を問わず `CountOfLines > 0` なら `DeleteLines` してから書き込む。ユーザーの VBE 設定には依存しない。
* **新規クラス・属性変更を伴うクラス:** `AddFromString` では `Attribute` 行（`VB_PredeclaredId` 等）を設定できないため、この場合に限り一時ファイル経由で `Import` する。一時ファイルは **CRLF**・**実行中の Windows の ANSI コードページ**（`GetACP()`。`target.codepage` ではない）で書く。LF のみの `.cls` は標準モジュールとして取り込まれ、コードページが違うと文字化けする（§13.7）。
* **`Import` / `Remove` の結果を確認する:** `Import` 後のコンポーネント名が要求した名前と一致しない場合（同名のコンポーネントが残っていて `Foo1` になった等）は、取り込んだコンポーネントを削除して失敗として扱う。`Remove` が失敗した場合は `Import` に進まない。
* **ドキュメントモジュール（`ThisWorkbook`, シート）:** 標準モジュールと同じく、コードモジュールの全行を削除してから、対応するファイル（§12.2）から生成したコードを書く（`Attribute` 行は `CodeModule` に現れないので変わらない）。モジュールの一部だけを書き換える RAS 管理領域（`'--- RAS BEGIN ---` / `'--- RAS END ---`）は廃止した。
  * **コードの無いファイル:** `RAS-GENERATED` 行のあるモジュール（以前に RAS が生成したもの）は、全行を削除して空にする。
  * **ファイルの無いシート:** `RAS-GENERATED` 行のあるモジュールのうち、このプロジェクトの同期が以前に書き込んだもの（`build/sync/<コード名>.vba` がある。§14.7.3）は、ファイルが削除されたものとして、全行を削除して空にする。そうでないものは、複製されたシート（`Worksheet.Copy` はモジュールのコードも複製する）のものと見て、コピー元のファイルを複製する（§14.7.2）。コピー元が分からないものは、書き込まずにそのまま残し、同期の結果に表示する（コードを消すことはしない）。警告では、ありうる出どころを分けて示す: ブックにほかに同じコードのシートがあれば、そのシートの複製。`ThisWorkbook` のモジュール（シートの複製では生じない）は、別の RAS プロジェクトがこのブックに書き込んだか、`build/sync/` を消す前にこのプロジェクトが書き込んだもの（残ったコードが呼ぶモジュールがブックに無いと、VBA のコンパイル エラーになる）。どちらとも決められないシートは、両方の可能性を示す。このプロジェクトで使わないコードは `--overwrite` を付けると消せる。
  * **手書きのコードが残っているモジュール:** `RAS-GENERATED` 行が無く、`Option` 文・コメント以外のコードがあるモジュールは、まず取り込み（§14.7.1）の対象になる。取り込みを無効にしている場合と、対応するファイルに既にコードがあって取り込めない場合は、同名の手書きの標準モジュールと同じくエラーとし、何も書き込まない（上書きを指定すると置き換える。§14.9.3）。対応するファイルにコードが無く、足す定型コード（§12.3）も無いモジュールは、そのまま残す。
  * **v0.9 以前の RAS が書いたモジュール:** 管理領域（`'--- RAS BEGIN ---` 〜 `'--- RAS END ---`）は、領域ごと取り除いてから上の規則を当てはめる（領域の外にコードが残れば手書きのコード、残らなければコードの無いモジュール）。
* **差分適用:** 内容ハッシュが Excel 側の現在のハッシュ（Bridge が `RtlComputeCrc32` で計算しキャッシュ）と同じモジュールはスキップする。
* **一括性:** 1回の同期で複数モジュールを更新する場合、適用前の本文を Bridge が保持し、途中で失敗した場合は元に戻す。
* **実行中・中断モード中は適用しない:** マクロ実行中やブレークモード中にコードを書き換えると状態リセットや異常終了を招くため、Bridge はアイドル状態になるまで適用を保留し、ステータスを「保留」として返す。
* **適用後のコンパイル確認（任意）:** `ras.toml` の `sync.compileCheck = true` の場合、Bridge が VBE の「VBAProject のコンパイル」を実行し、エラーがあれば該当箇所をソースマップで RAS 側の位置に変換して VS Code に診断として表示する。
  * コンパイルのコマンドは VBE の**メニュー バー**から `FindControl(Id:=578)` で探す（「デバッグ」ツール バーにあるとは限らない）。コントロールが無効（`Enabled = False`）なのは「コンパイル済み」の意味であり、失敗ではない。
  * コンパイル エラーは VBE のモーダルダイアログとして出るため、実行は §14.10.6 のダイアログ監視の下で行う。ダイアログを閉じる前に VBE の選択位置（`ActiveCodePane.GetSelection`）からモジュールと行を読み取る。読み取れなくても、ダイアログを閉じる処理と結果の分類は変えない。
* **状態リセットの通知:** コード書き換えで VBA の状態（グローバル変数）がリセットされる旨をステータスに表示する。`@init`（§12.3）が次回のマクロ入口で再初期化する。

### 14.7 Excel → ローカル方向（`--pull` / 自動）

* **RAS 管理モジュール:** 一方向（RAS → Excel）のみ。生成コードの先頭に `' RAS-GENERATED hash=<CRC32>` を記録し、VBE 上で編集された場合（ハッシュ不一致）は、VBE で足されたプロシージャと宣言を RAS のファイルに取り込み（§14.7.3）、それ以外の編集（生成したコードの書き換え・削除）を**ドリフト**として警告し、「RAS で上書き」「差分表示」「VBE 側の編集を `.vba.patch` として保存」を選択させる。生成したコードの逆トランスパイルは行わない。ドキュメントモジュール（§12.2）も同じ扱いで、RAS が生成したシートのモジュールを VBE で編集した場合も、足されたものは取り込み、それ以外はドリフトになる。
* **非管理モジュール（手書き VBA・ユーザーフォーム）:** 双方向同期する。`vba/` ディレクトリに `.bas` / `.cls` / `.frm` + `.frx` として保存する。Bridge は1〜2秒間隔で各モジュールの CRC32 を計算し、変化したものだけを共有メモリ経由で送り返す（ユーザーフォームのデザイナ情報 `.frx` はバイナリのため、変化検出時のみ一時ファイル経由で `Export` する）。ブック保存時（`Application.WorkbookBeforeSave`）にも同期する。
* **RAS からの非管理モジュール参照:** `vba/` 内の VBA モジュールの公開シグネチャを解析し、RAS から型付きで呼び出せるようにする（`import { Foo } from "vba:Module1";`）。

> **実装メモ（現行版）:** 非管理モジュールの同期は、ブックのファイルを読み書きするオフラインの方法だけを実装している（§14.7.5）。Bridge による変化の検出とライブ同期での送り返しは未実装。`vba:` インポートは §14.7.6。既定（`[sync] pull-unmanaged = true`）では、同期のたびにブックの手書きの VBA を RAS に変換してプロジェクトに取り込み、RAS 管理に移す（§14.7.1）。手書きの VBA を `vba/` のまま管理するときは `pull-unmanaged = false` にする。

#### 14.7.1 手書き VBA の取り込み（RAS 管理への移行）

ライブ同期（`ras sync`、`ras watch`、VS Code の言語サーバー）と `ras pack` は、書き込む前にブックの VBA プロジェクトを読み、RAS がまだ管理していない手書きのコードを RAS に変換してプロジェクトに取り込む。既存のブックをそのまま RAS のプロジェクトに移すための機能で、`ras.toml` の `[sync] pull-unmanaged = false` で無効にできる。

| ブックにあるもの | 取り込み先 | 条件 |
|---|---|---|
| 標準モジュール `Module1` | `src/Module1.ras` | `RAS-GENERATED` 行が無く、コードがある。プロジェクトに同名のモジュール（ファイル）が無い |
| シート `Sheet1`・`ThisWorkbook` のモジュールの手書きのコード | `objects/Sheet1.ras`・`objects/ThisWorkbook.ras`（§12.2） | `RAS-GENERATED` 行が無く、コードがある（`Option` 文・コメントだけのものは対象外）。対応するファイルが無いか、あってもコードが無い（§14.7.2 で作成したままのファイルは、取り込んだ内容で置き換える） |
| VBE で作ったユーザーフォーム `frmInput` | `forms/frmInput.form.json`・`forms/frmInput.ras`（§14.11.6 と同じ） | 目印の行（`' RAS-FORM`）が無い。`forms/` に同名のファイルが無い |
| クラスモジュール `Equipment` | `src/Equipment.ras` の `export class Equipment` | `RAS-GENERATED` 行が無く、コードがある。プロジェクトに同名のモジュール（ファイル）が無い |

* **クラスモジュール:** モジュールの変数はフィールド（`Private` は `private`）、プロシージャはメソッド、`Property` はアクセサー（§3.6）、`Class_Initialize` は `constructor()` にする。クラスの中の修飾しない参照には `this.` を付ける。定数と列挙型はクラスの前（ファイルのトップレベル）に置く。ファイル名がクラス名と同じなので、そのファイルの標準モジュールの名前は `Equipment_` になる（§12.1.1）。自作のイベント（`Event` / `RaiseEvent`）は `event` の宣言とその呼び出しにする（§12.2.2）。`Class_Terminate`・`Implements` には対応しない（`// TODO(VBA):`）。
* **VBA のまま残すもの:** RAS に書けないもの（`Declare`、`#If … #End If` で囲んだ宣言とプロシージャ、変換できない文のあるプロシージャ、変換してもコンパイルできないプロシージャ）は、`// TODO(VBA):` にせず、`vba` ブロック（§14.7.4）として VBA のまま取り込む。
* **変換:** `ras form pull` と同じ VBA → RAS の変換（§14.11.6）を使う。標準モジュールでは、`Public`（または省略）のプロシージャ・変数・定数・列挙型を `export` し、`Private` のものはそのモジュールの中だけのものにする。取り込むモジュール同士の参照は、修飾しない呼び出しを `import` にする（`Total(1)` → `import { Total } from "src/Module1"`）。モジュール名で修飾した呼び出し（`Module1.Total(1)`）は、`import` なしでそのまま使う（§12.1.2）。
* **シート・`ThisWorkbook`:** そのモジュールのファイル（§12.2）に変換する。標準モジュールに移すことはしないので、ほかのモジュールからの `Sheet1.Foo` の呼び出しも、ボタンに登録されたマクロ名（`Sheet1.Foo`）も、そのまま使える。
  * イベント プロシージャ（`Worksheet_Change`、`Workbook_Open` など）は `@on("Worksheet.Change")` / `@on("Workbook.Open")` を付けた関数にする。
  * `Me` は `this` にする。修飾なしで使われたシート（ブック）のメンバー（`Range("A1")`、`Cells(1, 1)`、`Name`）には `this.` を付ける（`this.range("A1")`。VBA ではシートモジュールの中の `Range` はそのシートを指すため）。
  * `Public` のプロシージャは `export function` にする。
  * シートの上の ActiveX コントロールのイベント プロシージャ（`CommandButton1_Click`）は `@on("CommandButton1.Click")` を付けた関数に、コントロールの参照（`Me.CommandButton1`、修飾なしの `CommandButton1`）は `this.CommandButton1` にする（§12.2.1）。
  * `Private WithEvents app As Application` は変数 `let app: Excel.Application;` に、そのイベント プロシージャ（`app_SheetChange`）は `@on("app.SheetChange")` を付けた関数にする（§12.2.2）。
  * 変換できないもの（TODO）として扱うもの: `@on` が扱わないイベント（`Workbook_SheetPivotTableUpdate` など）、`Public` の変数・定数などドキュメントモジュールのファイルに書けないもの（§12.2 の `E0650`）。
* **VBE で後から書いたコード:** RAS のコードが無かったシート（ファイルが無いか、コードの無いファイルのシート）に VBE でコードを書いた場合は、次の同期で上の規則どおり取り込む。RAS が生成したコードのあるモジュールに VBE で足したコードは、§14.7.3 で取り込む。
* **モジュール名:** 取り込んだモジュールの VBA 名はファイル名から決まる（§12.1.1）。`mod_Util` のように `_` を含む名前は `ModUtil` になり、ブックの `mod_Util` は置き換えるときに削除される。ほかのモジュールやシートと名前が重なる場合は取り込まない（メッセージを表示する）。シート・`ThisWorkbook` のモジュールは、名前を変えずにコード名のファイルに取り込む（`Sheet_Data` → `objects/Sheet_Data.ras`）。
* **元の VBA:** `vba/<名前>.bas`（シートは `.cls`、フォームは `.frm`）に、取り込んだ時点のコード（UTF-8・LF。v0.9 以前の RAS 管理領域は除く）を保存する。
* **フォームのデザイン:** ライブ同期では `VBComponent.Export` で書き出した `.frm` / `.frx` を読む（Excel が保存していない変更も含む）。`ras pack` ではブックのファイルから読む。

**置き換え:** 取り込んだファイルの 1 行目には目印 `// RAS-IMPORTED <名前>` を書く。目印のあるファイルについて、同期は次のように扱う。

| 取り込んだファイル | ブックの手書きのコード |
|---|---|
| `// TODO(VBA):` の行が無い | そのファイルから生成したコードで置き換える（上書きの指定は不要）。標準モジュール・フォーム・シート / `ThisWorkbook` のモジュールのどれも、モジュール全体を置き換える |
| `// TODO(VBA):` の行がある | 置き換えずにそのまま残す。そのファイルから生成するモジュールは書き込まない（`ThisWorkbook` の場合は、足す定型コード（§12.3）も書き込まない）。同期の結果に「置き換えていないもの」として表示する |

* 変換できなかった行（§14.11.6）が残ったまま置き換えると、その処理がブックから失われるため、`// TODO(VBA):` の行がある間は置き換えない。直して `// TODO(VBA):` の行を消すと、次の同期で置き換える。
* 置き換えが成功したら、目印の行を通常のコメント（`// ブックの VBA（<名前>）から変換したファイルです。…`）に書き換える。以降は通常の RAS モジュールとして扱う。行数は変えない（行番号付きの生成コードが変わらないように）。
* 取り込んだファイルはプロジェクトのビルドに含まれる。変換結果にコンパイル エラーがあると、ほかのビルド エラーと同じく同期しない（ブックは変わらない）。
* 目印が無く、プロジェクトの同名のモジュールとブックの手書きのモジュールが重なる場合は、従来どおりエラーにする（上書きを指定すると置き換える。§14.9.3）。
* `ras pack` は、ブックが Excel で開かれているとき（オーナーファイルがあるとき）と `--output` を指定したときは取り込まない。

#### 14.7.2 シートごとのファイルの作成

同期（`ras sync`、`ras watch`、VS Code の言語サーバー）と `ras pack` は、ブックの各ワークシートと `ThisWorkbook` について、そのモジュールのファイル `objects/<コード名>.ras`（`objects/Sheet1.ras`）・`objects/ThisWorkbook.ras`（§12.2）が無ければ作成する。§14.7.1 の取り込みの後に行う。`ras.toml` の `[sync] sheet-files = false` で無効にできる。

```typescript
// シート「売上」（コード名 Sheet1）のモジュールです（同期のときに作成しました）。
// このファイルに書いたコードが、ブックのシート Sheet1 のモジュールになります（仕様 §12.2）。
// イベントは @on("Worksheet.<イベント名>") を付けた関数で受け取ります。例:
//
//   @on("Worksheet.Change")
//   function onChange(target: Excel.Range) {
//       // セルの値が変わったとき。このシートは this で表します: this.range("A1")
//   }
```

* 作成するファイルはコメントだけなので、コードを書くまではブックのモジュールを変えない（§12.2 のコードの無いファイル）。
* **複製されたシート:** ファイルの無いシートのモジュールに `RAS-GENERATED` 行がある場合は、Excel での複製（見出しの右クリックの「移動またはコピー」、`Worksheet.Copy`）でコードごと複製されたシートと見て、コメントだけのファイルではなく、**コピー元のファイルを複製したもの**を作成する。生成したコードを RAS に逆変換するのではなく、同じコードを生成した RAS のファイルを写す。
  * **コピー元の決め方:** そのモジュールのコードを、各シートに前回書き込んだコード（`build/sync/<コード名>.vba`。無ければ今のファイルから生成したコード）と比べ、一致するシートをコピー元とする。比べ方は §14.7.3 と同じ（空白・大文字小文字・行番号の違いは無視する）。`RAS-GENERATED` 行のハッシュが同じシートから先に調べる。
  * **複製:** `objects/<コピー元のコード名>.ras` を、内容を変えずに `objects/<複製先のコード名>.ras` として写す。シート自身は `this` で書かれているので、写したファイルは複製先のシートのコードとして働く。コピー元のコード名を書いた箇所（`Sheet1.range(...)`）は書き換えない（コピー元のシートを指したままになる）。
  * **複製の後に VBE で足されたコード:** コピー元のコードと比べて足されたものがあれば、写したファイルに §14.7.3 の規則で取り込む。コピー元のコードから書き換え・削除されたものがある場合は、ファイルを写したうえで、そのモジュールをドリフト（§14.7）として扱う。
  * **コピー元が分からないもの:** どのシートのコードとも一致しないモジュール（ほかのブックから複製されたシート、コピー元のファイルが消されたシートなど）は、ファイルを作成せず、モジュールもそのまま残して、同期の結果に表示する。
  * `sheet-files = false` のときは複製も行わない。モジュールはそのまま残し、結果に表示する。
  * マクロが実行時に複製したシートは、同期を通らないので、複製されたコードのまま動く（`this` はそのシートを指す）。そのブックを保存した後で同期すると、上の規則でファイルが作成される。
* 次の場合は作成しない: 同名のファイルがある。どのシートにも対応しないファイルが `objects/` にある（シートのコード名を変えたものと見て作成せず、`E0610` のメッセージでファイル名の変更を案内する）。
* グラフシートは対象外。
* シートを残したまま削除したファイルは、次の同期で作り直す（コメントだけのファイル。モジュールに残っていた生成コードは §14.6 の規則で消える）。不要なら `sheet-files = false` にする。シートごと消すときは `ras sheet remove` を使う（§14.16）。
* `ras pack` も同じ規則で作成する（ブックが Excel で開かれているときと `--output` を指定したときは作成しない）。

#### 14.7.3 VBE で足したコードの取り込み

RAS が生成したモジュール（`RAS-GENERATED` 行がある）を VBE で編集した場合、同期は、生成したコードと今のモジュールを比べて、**足されたもの**を RAS のファイルに取り込む。VBE でシートのイベント プロシージャを足す（オブジェクトとプロシージャの一覧から選ぶ）、標準モジュールにプロシージャを書き足す、といった編集を、RAS のファイルに戻すためである。

* **対象:** 標準モジュールと、シート・`ThisWorkbook` のモジュール。クラスモジュールとフォーム（§14.11.7）は対象外。ライブ同期と `ras pack`（§14.7.1 と同じ条件）で行い、`[sync] pull-unmanaged = false` で無効になる。
* **比べる相手:** 前回書き込んだコード。同期と `ras pack` は、モジュールに書き込んだコードを `build/sync/<モジュール名>.vba` に保存しておく。これが無い場合（ほかの PC で同期した、`build/` を消した）は、今のソースから生成したコードと比べる。
* **比べ方:** モジュールを、宣言部（最初のプロシージャより前）の文と、プロシージャ（`Sub` / `Function` / `Property`。直前のコメントを含む）に分ける。VBE はコードを整形して保持するので、空白と大文字小文字の違い、行番号（`Erl` 用）の有無は無視する。

  | 今のモジュールにあるもの | 扱い |
  |---|---|
  | 前回のコードに無い名前のプロシージャ | **足されたもの。** RAS に変換して取り込む |
  | 前回のコードに無い宣言部の文（変数・定数・`Declare` など） | **足されたもの。** RAS に変換して取り込む |
  | 前回のコードと同じプロシージャ・宣言 | 生成したコードのまま |
  | 前回のコードと名前が同じで中身が違うプロシージャ、無くなったプロシージャ・宣言 | **ドリフト。** 取り込まない（§14.7 の警告と選択） |

* **取り込み:** 足されたものを §14.7.1 と同じ変換で RAS にし、そのモジュールのファイルの末尾に、コメント `// VBE で追加されたコードを取り込みました（<ハッシュ>）: <名前>` を付けて追記する。ハッシュは足されたコードのもので、同じものを二度追記しないための目印である（`// TODO(VBA):` が残って置き換えを待っている間も、同期のたびに同じ比較になるため）。足された元の VBA は `vba/<名前>.bas`（シートは `.cls`）に保存する。
  * シート・`ThisWorkbook` のモジュールに足されたイベント プロシージャは `@on` のハンドラになる（`Worksheet_Activate` → `@on("Worksheet.Activate")`、`CommandButton2_Click` → `@on("CommandButton2.Click")`）。同じイベントのハンドラがそのファイルに既にある場合、VBE では同じ名前のプロシージャを 2 つ書けないので、これは「中身が違うプロシージャ」（ドリフト）になる。
  * 追記したコードに `// TODO(VBA):` の行がある間は、§14.7.1 と同じく、そのモジュールには書き込まない（ブックのコードを残す）。
  * 追記したファイルがコンパイル エラーになる場合（ファイルにある名前と重なる、プロジェクトに無い手書きのプロシージャを呼んでいるなど）は、ファイルを追記の前の内容に戻し、ドリフトとして扱う。
* **書き込み:** 取り込んだ後のファイルから生成したコードで、そのモジュールを書き換える（上書きの指定は不要）。ドリフトが残っているモジュールは、足されたものだけを取り込み、モジュールには書き込まない（ドリフトの選択を待つ。「RAS で上書き」を選ぶと、取り込んだ後のファイルから生成したコードで書き換える）。
* 同期の結果に、取り込んだプロシージャの名前と追記先のファイルを表示する。

#### 14.7.4 VBA のまま書くブロック（`vba`）と、取り込みでの型に基づく書き換え

**`vba` ブロック:** ファイルのトップレベルに `` vba`…` `` と書くと、バッククォートの中の VBA を、そのファイルのモジュールにそのまま出力する。RAS に書けない VBA（`Declare` の `As Any`、条件付きコンパイル、後ろへ飛ぶ `GoTo` など）を、プロジェクトの中に置いておくためのものである。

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

* **書ける場所:** `src/` のモジュール、`objects/` のファイル、フォームのコードビハインドのトップレベル。型定義ファイル（`.d.ras`）とクラスの中には書けない。
* **中身:** 書いたとおりに出力する。エスケープ（`\n`）も `${…}` も解釈しない。`` ` `` は書けない。行番号（`Erl` 用）は付けない。
* **出力する位置:** 宣言（`Declare`・変数・定数・`#If` で囲んだ宣言）はモジュールの宣言部に、プロシージャ（`Sub` / `Function` / `Property`）はそのモジュールの生成したプロシージャの後ろに出力する。両方を含むブロックは、最初のプロシージャの行（それを囲む `#If` があればその行、すぐ上のコメントの行も含む）の前で分ける（VBA では、プロシージャの後ろに `Declare` を書けないため）。
* **RAS からの呼び出し:** ブロックの中のプロシージャは RAS からは見えない。呼び出すには、同じファイルに `declare function 名前(引数): 戻り値の型;`（`Sub` は `void`。ほかのモジュールからも使うなら `export`）を書く。宣言した名前はそのまま出力される（`Trim` のような VBA の関数と同じ名前でも `_` は付かない）。シート・フォームのファイルで `export declare function` と宣言した名前は、`export function` と同じく、そのシート・フォームのメンバーになる（ファイルの中からは `Foo(...)` / `this.Foo(...)`、ほかのモジュールからは `Sheet1.Foo(...)`）。イベント プロシージャ（`Worksheet_Change` など）をブロックに書いたときは、宣言は書かない（Excel が呼ぶ）。`ThisWorkbook` の `Workbook_Open` は、コンパイラが生成するため（§12.3）ブロックには書けない（取り込みで VBA のまま残すときは `Workbook_Open_VBA` と名前を変えてブロックに置き、`@on("Workbook.Open")` のハンドラから呼ぶ）。
* **ブロックの中から RAS のコードを呼ぶとき:** 生成される VBA の名前で書く。列挙型のメンバーは `列挙型_メンバー`（`Level_lvHigh`）、VBA の関数と同じ名前の関数・変数は末尾に `_` が付く（`Trim_`）。
* **モジュールの公開範囲:** `vba` ブロックのあるモジュールには `Option Private Module` を付けない。
* **Excel なしの実行（`ras run` / `ras test`）:** ブロックは実行されない。宣言した関数を呼ぶと実行時エラーになる。

**取り込み（§14.7.1）での扱い:** 取り込みは、変換（VBA → RAS）の後で、次の順に仕上げる。

1. **型に基づく書き換え:** VBA が暗黙に行うことのうち、型が分からないと決められないものは、取り込んだファイルをプロジェクトとして型チェックし、その結果で書き換える。書き換えは、VBA と同じ結果になるものに限る。

   | 変換した RAS | 型 | 書き換え |
   |---|---|---|
   | `if (n)`・`while (n)` | 数値・列挙型 | `n != 0` |
   | `!n` | 整数 | `~n`（VBA の `Not` はビット演算） |
   | `a && b`・`a \|\| b` | 整数（片方は `any` でもよい） | `a & b`・`a \| b` |
   | 値として使った `Range`（比較・代入・文字列への埋め込み・条件） | `Excel.Range` | `.value` を付ける（既定メンバー） |
   | `f(…) = v`（関数が `Range` を返す） | `Excel.Range` | `f(…).value = v` |
   | 数値・文字列・日付・真偽値の間の代入 | — | `cStr(x)`・`cLng(x)`・`x as int` など。真偽値 → 数値は `(x ? -1 : 0)`、数値 → 真偽値は `x != 0` |
   | 数値と文字列・日付・真偽値の比較 | — | 文字列・日付は `cDbl(x)`（日付は日数として比べる。`d > 0` は日付が入っていること）、`true` / `false` は `-1` / `0` |
   | 文字列に埋め込んだ真偽値（`&` でつないだもの） | `boolean` | `cStr(x)`（VBA の `&` は `True` / `False`、テンプレートリテラルは `true` / `false`） |
   | 名前付き引数の大文字・小文字の違い（`fileName:` と `filename`） | — | 引数の名前の綴りにする（VBA の名前付き引数は大文字と小文字を区別しない） |
   | `letValue(x)`（`Set` を付けない代入の右辺） | `Range` は `x.value`、数値・文字列などは `x` | 型が分からないもの（`any`・`object`）は `letValue(x)` のまま残る |

   `ras check --fix` の機械的な修正（Excel / VBA のメンバーの綴りなど）も同時に行う。
2. **コンパイルできないプロシージャ:** 1 の後もエラーが残るプロシージャは、そのプロシージャだけを `vba` ブロック（と `declare function`）に置き換えて、取り込み直す。元の VBA に誤りがあるプロシージャ（VBA は使うまでコンパイルしないので、使われていないプロシージャの誤りは残りやすい）も、こうして元のまま残る。ブロックの中の、プロジェクトの名前（列挙型のメンバー・`Trim_` のような名前）は、生成される VBA の名前に書き換える。クラスのメソッドと `Property` は `vba` ブロックにできないので、エラーのまま残る。
3. 同期の結果に、VBA のまま残したプロシージャの名前を表示する。

変換の段階で VBA のまま残すもの（`vba` ブロック）には、ほかに次がある。`Declare`、条件付きコンパイルの範囲、変換できない文を含むプロシージャ（`Resume` / `Resume Next` のあるエラー処理、ブロックの中へ飛ぶ `GoTo`、`GoSub` など）、モジュールの大きさを指定した配列（`Private a(1 To 8) As String`）、大きさが数でない配列のフィールドを持つ `Type`（大きさが数なら `@bounds` のフィールド、§2.5.1）とシート・`ThisWorkbook`・フォームの `Type`（それらのファイルには `struct` を書けない）。それらを使うプロシージャも VBA のまま残し、`declare function` の引数の型は `any` にする。ほかの `Type` は `struct` にする。

取り込みとは別に、シートと `ThisWorkbook` のファイルの関数で、`Worksheet` / `Workbook` の隠れたメンバー（Excel 5 のイベント `OnSheetActivate`・`OnDoubleClick`・`OnEntry`・`OnCalculate` など、`Buttons` などの描画オブジェクトのコレクション）と同じ名前のものは、VBA では末尾に `_` を付けた名前で出力する（そのままでは「このメンバー識別子は既にオブジェクト モジュールの中に存在しています」でコンパイルできない）。

**取り込みが使う組み込み:**

| 名前 | 意味 | VBA |
|---|---|---|
| `letValue(x)` | VBA の `v = x`（`Set` なし）が入れる値。`x` がオブジェクトなら既定メンバーの値（`v = ws.Range("A1")` はセルの値）、それ以外は `x` | `RAS_LetValue(x)` |
| `dynamicArray()` | `Dim a()` が宣言する、まだ要素のない配列（`isArray` は真、`uBound` は `redim` するまで実行時エラー 9）。`any` の変数の初期値に使う（§4.6） | `RAS_DynamicArray()` |
| `isAllocated(a)` | 配列に要素を入れる場所があるか（`dynamicArray()` のままの配列と `erase` した後は偽）。VBA のコードの `Not Not a`（配列変数）をこれに、`Not a` を `(isAllocated(a) ? 1 : -1)` にする | `RAS_IsAllocated(a)` |

VBA の配列は、宣言した下限のまま扱うため、取り込みでは `any`（§4.6）にする（`Dim a() As String` → `let a: any = dynamicArray();`、`ReDim a(1 To n)` → `redim(a, 1, n);`、`a(i, j)` → `a[i, j]`）。

#### 14.7.5 `vba/` の書き戻しと `ras sync --pull`

`[sync] pull-unmanaged = false` のプロジェクトでは、手書きの VBA を RAS に取り込まず、`vba/` のファイルとして管理する。

* **書き戻し（`ras pack`）:** `vba/` の `.bas`（標準モジュール）と `.cls`（クラスモジュール）を、ブックの同名のモジュールとして書き込む（名前の大文字小文字は区別しない。ブックにあればその綴り）。RAS が生成するモジュール（`src/` のファイルと同名、取り込み済み、`build/sync/` に記録のあるもの、`RAS-GENERATED` 行のあるもの）と、ブックでシート・`ThisWorkbook`・フォームのモジュールであるものは書き込まない。`.frm` は `.frx`（デザイナー）を持たないので書き込まず、警告する。`vba/` から消したファイルのモジュールは、ブックから削除しない。
  * **書き込む形:** ファイルの `Attribute VB_Name` 行から後を CRLF にして書く。VBE のエクスポート形式（`VERSION` と `BEGIN … END` のある `.cls`）も読める。`Attribute VB_Name` 行の無いファイルには付け、クラスには VBE でクラスを足したときと同じ `Attribute` 行（`VB_PredeclaredId = False` など）を付ける。
* **取り込み（`ras sync --pull`）:** ブックのファイルを読み、`ras unpack` と同じく非管理モジュールを `vba/` に書く（RAS 管理モジュールのドリフトは `build/drift/`）。ブックが Excel で開かれているときは、保存されている内容を読む旨を警告する（保存していない変更は入らない）。
* **どちらが変わったか:** 取り出し・取り込み・書き戻しのたびに、そのときのモジュールの内容（LF・末尾の空行を除く）を `build/unmanaged/<モジュール名>.vba` に記録し（基準）、次の同期ではファイルとブックのそれぞれを基準と比べる。
  | 変わった側 | `ras pack` | `ras sync --pull` |
  |---|---|---|
  | ファイルだけ | 書き込む | ファイルを残し、`ras pack` で書き込めると表示する |
  | ブックだけ | 書き込まず、`ras sync --pull` を案内する警告 | ファイルを置き換える |
  | 両方（基準が無く内容が違う場合も） | エラー（`--overwrite` でファイルの内容を書き込む） | エラー（`--overwrite` でブックの内容に置き換える） |
* `ras unpack` は、従来どおり比べずにファイルを置き換える（基準は記録する）。基準の対象は標準モジュールとクラスモジュールだけで、シートのモジュールとフォームは `--pull` でも常にブックの内容で置き換える。

#### 14.7.6 `vba:` インポート

`import { Tax, RATE } from "vba:Legacy";`（`import * as L from "vba:Legacy";` も）は、`vba/Legacy.bas` の公開の名前を型付きで取り込む。

* **対象:** `vba/` の標準モジュール（`.bas`）。モジュール名は大文字小文字を区別しない。ファイルが無いときは `E0120`。読むのは、どこかのファイルが `"vba:…"` を書いているモジュールだけである。
* **取り込む名前:** `Private` でない `Sub` / `Function`（`declare function`）、`Public` / `Global` の定数（`declare const`。数値・文字列・真偽値のリテラルなら値も）と変数（`declare let`。代入できる）、`Public Enum`（値が数値のリテラルか省略のもの）。`Property`・`Type`・`Declare`・`Private` の名前は取り込まない。名前に `export` は要らない（取り込める名前がすべて公開）。
* **型:** §14.7.1 の変換と同じ（`Long` → `int`、`Integer` → `short`、`Range` → `Excel.Range`、型の無いもの → `any`、プロジェクトの外のクラス → `object`）。`ByVal` でない `Variant` の引数は `byref`、`Optional` は省略可能、`ParamArray` は `...rest: any[]`。RAS のキーワードと重なる名前には `_` を付ける（VBA には元の名前で出力する）。
* **出力:** モジュール名を付けて呼ぶ（`Legacy.Tax(100&)`、`Legacy.RATE`）。ほかのモジュールに同じ名前の手続きがあっても、そのモジュールのものを呼ぶ。
* **グローバルではない:** `types/*.d.ras` の宣言と違い、`import` したファイルでしか使えない。
* **デバッグ実行（§14.10）:** 手続きは手書き VBA と同じく Excel で実行する（Excel の無い環境では `W0511`。テストでは `mockRun("Legacy.Tax", …)`）。定数はリテラルの値、変数はデバッグ実行の中だけの値（型のゼロ値から始まる）になる。
* `pull-unmanaged = true`（既定）のプロジェクトでは、ブックの手書きのモジュールは同期のたびに RAS に取り込まれる（§14.7.1）ので、`vba:` インポートは `pull-unmanaged = false` と組み合わせて使う。

### 14.8 ソースマップとデバッグ

* 生成 VBA の各文と RAS ソース位置の対応を `build/*.rasmap` に保存する。
* `--erl` オプション（デバッグビルド既定）で生成 VBA に行番号を付与し、実行時エラーの `Erl` から RAS ソース位置を復元して表示する。
* VS Code 拡張の「生成 VBA を表示」では、カーソル位置に対応する VBA 行をハイライトする。
* ブレークポイントを使ったデバッグは、VBA ではなく JavaScript ランタイム上で行う（§14.10）。ソースの中で止める `debugger;` 文（§14.10.9）も、VBA ビルドでは何も出力しない。

### 14.9 オフライン書き込み（Excel 非起動）

Excel を起動せず、ブックファイル内の VBA プロジェクトを ras が直接読み書きする。初版から対応する。CI でのビルド・配布物の生成、Excel が無い環境での作業、ブックを閉じている間の反映に使う。

#### 14.9.1 対象ファイル

| 形式 | 対応 |
|---|---|
| `.xlsm` / `.xltm` / `.xlam` | 対応（OPC zip 内の `xl/vbaProject.bin`） |
| `.xlsb` | 対応（同上） |
| `.xlsx` | `ras pack` 時に `.xlsm` へ変換して出力（`--convert`）。元ファイルは書き換えない |
| `.xls`（BIFF8） | 対象外 |

#### 14.9.2 ファイル構造と書き込み手順

`vbaProject.bin` は複合ファイル（CFB）で、[MS-OVBA] に従い以下を書き換える。

1. **`VBA/<モジュール>` ストリーム:** モジュールソースを target のコードページ（§13.7）でエンコードし、MS-OVBA の圧縮形式で格納する。P-code（パフォーマンスキャッシュ）は書き込まず、ストリームはソースのみとする（`MODULEOFFSET = 0`）。
2. **`VBA/_VBA_PROJECT` ストリーム:** パフォーマンスキャッシュ無しを示す最小形（7 バイトヘッダ、Version = `0xFFFF`）に置き換える。これにより Office は次回オープン時にソースから再コンパイルし、ビルド番号の異なる Office 間（32bit / 64bit 含む）でも P-code 不整合が起きない。
3. **`VBA/dir` ストリーム（圧縮）:** `PROJECTCODEPAGE`、モジュールレコード（名前・Unicode 名・ストリーム名・種別・`MODULEOFFSET`・`MODULEPRIVATE` 等）を、追加・削除・名前変更に合わせて再生成する。
4. **`PROJECT` ストリーム:** `Module=` / `Class=` / `Document=` / `BaseClass=` 行と `[Workspace]` セクションを再生成する。`ID`・`CMG` / `DPB` / `GC`（保護情報）・`HelpFile` 等の既存値は保持する。
5. **`PROJECTwm` ストリーム:** モジュール名の MBCS / Unicode 対応表を再生成する。
6. **クラス属性:** `VB_PredeclaredId` 等の `Attribute` 行はソース先頭に含めて格納する（ライブ同期で `Import` が必要だった制約はオフラインでは無い）。
7. **ドキュメントモジュール:** `ThisWorkbook` とシートモジュールは、`xl/workbook.xml` の `workbookPr/@codeName` と各シートの `sheetPr/@codeName` に対応するもののみ書き換える。モジュールのソース全体を、対応するファイル（§12.2）から生成したコードに置き換える（先頭の `Attribute` 行は元のまま残す。手書きのコードが残っているモジュールなどの扱いは §14.6 と同じ）。`ras pack` と同期は、シートを作成・削除しない（シートの追加・複製・削除は `ras sheet`。§14.16）。`objects/` のファイルに対応するシートがブックに無い場合はエラーとする（`E0610`。§12.2）。
8. **ユーザーフォーム・その他のストレージ:** 非管理の標準モジュール・クラスモジュールは、`pull-unmanaged = false` のとき `vba/` から書き込む（§14.7.5）。非管理のフォーム（デザイナストレージ）は書き換えない（`vba/` の `.frm` / `.frx` からの再構成は未実装）。`forms/` のフォームは FormSpec からデザイナストレージを生成して書き込む（§14.11）。変更が無いストレージはバイト単位でそのまま保持する。
9. **OPC パッケージ:** `vbaProject.bin` のパート・リレーション・`[Content_Types].xml`（`application/vnd.ms-office.vbaProject`、ブック本体の content type を macroEnabled 版に）を整合させる。それ以外のパートは zip エントリを再圧縮せずそのままコピーする。

#### 14.9.3 安全性

* **原子的な書き込み:** 同じディレクトリの一時ファイルに書き出し、検証（後述）後に置き換える。置き換え前のファイルを `build/backup/` に保持する（世代数は `ras.toml` で指定）。
* **ロック検出:** 対象ブックが Excel で開かれている（ファイルがロックされている、または ROT に存在する）場合はオフライン書き込みを行わず、ライブ同期（§14.1〜14.8）に切り替える。`--force-offline` は用意しない。
* **書き込み後の検証:** 書き出した `vbaProject.bin` を ras 自身で再度読み込み、全モジュールのソースが一致することを確認する。
* **デジタル署名:** VBA プロジェクトが署名されている場合、書き換えで署名は無効になる。ras は警告を出したうえで署名パート（`vbaProjectSignature*.bin`）を削除する。`ras.toml` の `pack.sign` で署名用証明書を指定した場合は再署名する。
* **パスワード保護されたプロジェクト:** 保護（`DPB`）されている場合は書き込み・読み出しともエラーとする。
* **オーナーファイルの残骸:** ロック検出はオーナーファイル（`~$Book.xlsm`）の有無も見る。Excel が異常終了するとこのファイルが残り、開いていないのに「開かれている」と判定され続けるため、エラーメッセージで該当ファイルの削除を案内する。
* **手書きモジュールを黙って置き換えない:** ブックに、RAS が生成したものではない（`RAS-GENERATED` 行を持たない）同名の標準モジュール・クラス・フォームがある場合と、ファイルにコードのあるシート・`ThisWorkbook` のモジュールに手書きのコードがある場合（§14.6）はエラーとし、何も書き込まない（名前の比較は大文字小文字を区別しない）。`--overwrite` で置き換えを許可する。
* **VBE でしか見つからないコンパイル エラーを事前に検出する:** オフライン書き込みはコンパイルを行わないため、ブックを開いて初めて VBE のダイアログで判明する種類の誤りは、書き込み前に検査する。
* **ドキュメントモジュールの `Option` 文:** モジュール全体を生成するので、ほかのモジュールと同じく `Option Explicit` / `Option Compare Binary` を先頭に出力する（§12.2）。

#### 14.9.4 オフライン読み出し（`ras unpack`）

* `VBA/<モジュール>` ストリームのソース部分を展開し、コードページから UTF-8 に変換して取り出す。非管理モジュール・フォームは `vba/` に、RAS 管理モジュールはドリフト検出（§14.7 と同じ `RAS-GENERATED hash`）にのみ使う。
* ソース部分が P-code と一致しない「VBA stomping」状態のファイルを検出した場合は警告する（ソース側を正とする）。
* 取り出した標準モジュール・クラスモジュールの内容は、書き戻しと `ras sync --pull` が変わった側を決める基準として `build/unmanaged/` に記録する（§14.7.5）。
* `vba/` のファイルは UTF-8・LF で保存する（差分を取りやすくするため）。VBE のエクスポート形式（ANSI コードページ・CRLF）ではないので、VBE の「ファイルのインポート」には使えない。

#### 14.9.5 Excel 経由の書き込み（`ras pack --via-excel`）

Windows で、Excel のオブジェクト モデルを通して書き込む。ブックの保存を Excel 自身に任せたいとき（オフライン書き込みが作ったファイルを Excel が受け付けない場合など）に使う。

* **起動:** 新しい Excel を画面に表示せずに起動し（`Excel.Application` を作る）、`DisplayAlerts`・`EnableEvents` を無効、`AutomationSecurity` を `msoAutomationSecurityForceDisable` にして（`Workbook_Open` などのマクロを実行しない）、リンクを更新せずにブックを開く。
* **書き込み:** ライブ同期（§14.6、§14.7.1、§14.7.2）と同じ処理で、手書きの VBA の取り込み、モジュール・ユーザーフォームの書き込みを行う。前提も同じ（「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」）。
* **保存:** 書き込んだら保存し（`--output` があれば `SaveCopyAs` でそのファイルに書き、ブックは変えない）、ブックを閉じて Excel を終了する。コンパイル エラーなどで何も書き込まなかったときは保存しない。`ribbon.xml`（§12.5）は、保存したファイルにオフライン書き込みで書き込む。
* **制限:** ブックが Excel で開かれているときはエラー（`ras sync` を使う）。`--convert` とは併用できない。`vba/` の書き戻し（§14.7.5）は行わない。Windows 以外ではエラー。

#### 14.9.6 `ras setup`

* 現在のユーザーの各バージョンの Excel（`HKEY_CURRENT_USER\Software\Microsoft\Office\<バージョン>\Excel` のあるもの）について、「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」の設定（`…\Excel\Security` の DWORD 値 `AccessVBOM`）を表示し、無効のものを有効にする。
* 変更する前に、変更するレジストリ値と意味（このユーザーが実行するプログラムがブックの VBA を読み書きできるようになること）を表示し、確認する（`--yes` で確認しない。端末でないときに `--yes` が無ければ何も変えない）。
* `--check` は表示だけ（どれかが有効なら終了コード 0）。`--disable` は無効に戻す。
* グループ ポリシー（`Software\Policies\Microsoft\Office\<バージョン>\Excel\Security`、ユーザー・コンピューター）が値を決めているときは、ユーザーの設定は効かないことを警告する。
* 開いている Excel は、起動し直すと新しい設定になる。RASBridge は使わないので（§14.2 の実装メモ）、インストールしない。Windows 以外ではエラー。

#### 14.9.7 RAS on web 用のソースの埋め込み（`ras pack --web`）

`ras pack --web`（または `ras.toml` の `[pack] web = true`）は、VBA を書き込むのと同じ書き込みで、テスト以外の RAS のソースをブックに埋め込む。RAS on web（§14.10.11）は、このソースをブラウザーでコンパイルしてマクロを動かす。Excel での動作は変わらない（埋め込みは Excel から見えないデータで、VBA にもシートにも影響しない）。

* **置き場所:** カスタム XML パーツ（`customXml/item<N>.xml`。Excel の `Workbook.CustomXMLParts`）。Excel は保存のときにパーツの番号を振り直すので、ファイル名ではなく最上位の要素の名前空間 `urn:ras:web` で見つける。関連するパーツ（`customXml/itemProps<N>.xml`、そのリレーション、`xl/_rels/workbook.xml.rels` の `customXml` のリレーション、`[Content_Types].xml`）も一緒に書く・消す。
* **形式:**

  ```xml
  <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
  <ras:web xmlns:ras="urn:ras:web" format="1" ras="0.3.0" sha256="…"><ras:data>UEsDBBQAAAAI…</ras:data></ras:web>
  ```

  `ras:data` はファイルをまとめた zip を base64 にしたもの（Excel がパーツを書き直すときの空白・改行の扱いに左右されないように。読むときは空白を無視する）。`sha256` は zip のハッシュで、合わない埋め込みは壊れたものとして使わない。`format` は埋め込みの形式の版（今は 1。新しい形式は読まない）、`ras` は書き込んだ `ras` の版。
* **入れるもの:** `src/`・`objects/`・`types/` の `.ras`（`[[shared]]` のファイルは、プロジェクトの中のファイルはその場所に、外のファイルは `src/<名前>.ras` に置いた形で）、`forms/` のファイル（デザイン・コードビハインド・画像）、書き直した `ras.toml`（`[project]`・`[target]`・`[build]`・`[doevents]`・`[lint]`・`[init]` だけを残し、`project.workbook` を除く）、`manifest.json`。`test/`・`vba/`・`ribbon.xml`（ブックの `customUI` にある）・`build/` は入れない。ソースはコメントも含めてそのまま入る。
* **`manifest.json`:** `format`・`ras`・`project`（プロジェクト名）・`codepage`・`files`（ファイルの一覧）・`modules`（書き込んだ後のブックで RAS が生成したコードを持つ VBA の各モジュールの名前と、先頭行の `' RAS-GENERATED hash=` の値。同じ書き込みで書いたものと、生成したコードが同じで書き直さなかった文書モジュール）。
* **鮮度:** 埋め込みと VBA は別々に変わりうる（VBE で直した、Web モードでない書き込みをした）。開くときに `modules` とブックの VBA を比べて、次を知らせる: 先頭行のハッシュが違う・RAS が生成したのに記録が無いモジュール（別の書き込みのもの）、ハッシュは合うが本体が変わっているモジュール（ドリフト。§14.7）、記録にあってブックに無いモジュール、`RAS-GENERATED` の無いコードのあるモジュール（手書きの VBA。Web では動かない）。ただし、フォームのコードは `RAS-GENERATED` の行を持たないので、`files` に `forms/<名前>.form.json` のあるフォームと、ダイアログのフォーム `RAS_Dialog`（§14.11.15）は手書きとしない。
* **書き込み:** `--web` が無く `[pack] web` も `true` でない `ras pack` は、ブックに埋め込みがあれば消す（VBA より古いソースを残さない）。`--no-web` は `[pack] web = true` を打ち消す。埋め込みを書くときは、JavaScript への変換（`--target js`）のエラーをエラーとして書き込まず、`ras check --target stand-in` の警告（§14.10.8）を出す。埋め込みが 5 MB を超えるときは警告する。書いた・消したことは結果に出す。
* **ほかの入口:** `ras pack --via-excel` は、Excel で保存したファイルにオフライン書き込みで埋め込む。`ras sync` は `Workbook.CustomXMLParts` で同じ内容を書く・消す。プレイグラウンドは「.xlsm でダウンロード」の ▼ の「RAS on web 用に .xlsm でダウンロード」で埋め込む。
* **取り出し（`ras unpack --web [--out <フォルダー>]`）:** 埋め込みをプロジェクトのフォルダーとして取り出す（既定はブックと同じフォルダーの `<ブック名>/`。同じ名前のファイルがあれば何も書かずにエラー）。`ras.toml` の `workbook` はそのブックにする（取り出したフォルダーからの相対パス。ドライブが違えば絶対パス）。ソースを無くしたときの復元と、中身の確認に使う。

---

### 14.10 デバッグ実行（JavaScript ランタイム）

VS Code 上でブレークポイント・ステップ実行・変数の確認を行うための、VBA とは別の実行経路。RAS のソースを JavaScript に変換して Node.js 上で動かし、Excel の操作が必要な箇所だけを COM 経由で実際の Excel に対して行う。Excel の無い環境（macOS・Linux、Excel の入っていない Windows）では、プロジェクトのブックを読み込んだ互換レイヤーに対して行う（§14.10.8）。

#### 14.10.1 方針

* **デバッガは自作しない:** 出力は CommonJS モジュールと Source Map（v3）であり、デバッガ本体は VS Code 組み込みの JavaScript デバッガ（js-debug）をそのまま使う。
* **書いたとおりに動かす:** インライン展開・ループ融合・一括転送・`DoEvents` 自動挿入（§8〜§10.4）は適用しない。RAS の 1 文が JavaScript の 1 文に対応し、ローカル変数名もそのまま残る。
* **VBA ビルドの代わりではない:** 意味論は VBA ビルドに合わせるが（§14.10.4）、実行タイミング・最適化後の挙動・Excel 起点の呼び出しは再現しない（§14.10.5）。実機で起きたエラーの位置は従来どおり `Erl` とソースマップ（§14.8）で特定する。

#### 14.10.2 出力（`ras build --target js`）

`build/debug/` に次のファイルを出力する（ビルドのたびに作り直す）。

| ファイル | 内容 |
|---|---|
| `<モジュール>.js` / `<モジュール>.js.map` | モジュールごとの JavaScript と Source Map。マッピングは文単位で、`sources` は `.ras` ファイルへの相対パス。標準ライブラリ（`<stdlib>/…`。ディスクにファイルが無い）のモジュールだけ、`sourcesContent` にソースの本文を入れる |
| `@forms/<フォーム名>.js` / `.js.map` | フォームのコードビハインド（`forms/<フォーム名>.ras`）。§14.10.7 |
| `ras-runtime.js` | ランタイム（`$rt`）。数値変換・オーバーフロー検査・文字列関数・エラーオブジェクト・VBA 標準関数・Excel へのアクセス |
| `ras-forms.js` | ユーザーフォームのランタイム（MSForms のオブジェクトとイベント、フォームを表示するホストとの通信）。§14.10.7 |
| `ras-scripting.js` | COM の無いときの `Scripting.FileSystemObject`・`Scripting.Dictionary`・`VBScript.RegExp`・`ADODB.Stream`。§14.10.5 |
| `ras-excel.js` | Excel 互換レイヤー（`Application`・`Workbook`・`Worksheet`・`Range` などのオブジェクトと、ブック・シートのイベント）。Excel の無いときに使う。§14.10.8 |
| `ras-main.js` | ランチャー。`node --enable-source-maps build/debug/ras-main.js <モジュール名.関数名>` で実行する（`--list` で実行可能な関数を JSON で出力） |
| `ras-debug.json` | 実行可能な関数の一覧とフォームの一覧（VS Code 拡張が読む） |

実行できるのは、引数なしで呼べるトップレベル関数と `Main`（トップレベルの文）、およびフォーム（`<フォーム名>.show` で、フォームを表示する。§14.10.7）。実行前にモジュール初期化と `@init` 関数を一度だけ実行する（VBA の `RAS_EnsureInit` と同じ）。

#### 14.10.3 Excel との接続

* ランタイムは Node アドオン `ras_com.node`（`crates/ras-com`、Windows 専用）を介して `IDispatch` を遅延バインディングで呼び出す。生成コードは `$rt.get(obj, "Value")` / `$rt.put(...)` / `$rt.call(obj, "Cells", [r, 3])` のように、プロパティ取得・設定・メソッド呼び出しを明示的に区別して呼ぶ。
* 接続先は §14.3 と同じ規則で決める: `ras.toml` の `workbook` を ROT から探し、開いている Excel インスタンスに接続する。開かれていなければ起動中の Excel で開く。Excel が起動していなければ、ブックをダブルクリックと同じ方法（`ShellExecute`）で開き、ROT に現れるまで最大 60 秒待つ。`CreateObject("Excel.Application")` で起動したオートメーション用の Excel は使わない（VBA プロジェクトへのアクセスなどが通常の起動と異なり、実行後に残ったインスタンスでは同期や「Excelで実行」ができなくなるため）。`workbook` が未指定ならアクティブブックを使う。
* ROT に載らない開き方がある（アドインとして読み込まれた `.xlam`、OneDrive / SharePoint の同期フォルダーにあり `FullName` が URL になるブック）。そのため `Workbooks.Open` の前に、接続した Excel の `Workbooks(<ファイル名>)` を直接引き、同じブック（フルパスが一致、または `FullName` が URL）ならそれを使う。同名の別のブックが開いている場合は、Excel のダイアログを待たずにエラーにする。
* `ThisWorkbook` はそのブック、シートのコード名（`Sheet1` など）は `CodeName` が一致するシート、その他のグローバル（`activeSheet`、`range(...)` など）は `Application` のメンバーとして解決する。メンバーはタイプ ライブラリの綴りで呼び出す（COM の名前解決は大文字小文字を区別しない）。
* Excel がセル編集中・モーダルダイアログ表示中で呼び出しを拒否した場合（`RPC_E_CALL_REJECTED` 等）は、最大 60 秒までバックオフしながら再試行する。待っている間の通知は §14.10.6。
* Excel のプロセスが無くなった場合（`RPC_S_SERVER_UNAVAILABLE` / `RPC_E_DISCONNECTED` 等）は、接続が切れた旨のエラーにする。
* 値の対応: `Empty` / `Null` / `Nothing` → `null`、日付 → 日付オブジェクト（シリアル値を保持）、セルのエラー値 → エラー値オブジェクト、`Range.Value` の 2 次元配列 → 0 始まりの行配列。
* VS Code 拡張は VS Code に同梱のランタイムを Node モード（`ELECTRON_RUN_AS_NODE`）で起動して使うため、Node.js を別途インストールする必要はない。組み込みデバッガの `launch` はこの環境変数を取り除いてしまうので、拡張がプロセスを起動し、デバッガは `attach` で接続する。

#### 14.10.4 VBA ビルドと合わせている意味論

* 整数演算のオーバーフロー（エラー 6）、ゼロ除算（エラー 11）、配列の範囲外アクセス（エラー 9）は実行時エラーになる。整数の除算・`as` による変換はゼロ方向への切り捨て。
* `any`（`Variant`）から型付き変数への代入は変換する（空セル → `0` / `""`、数値文字列 → 数値、変換できなければエラー 13、整数への変換は銀行丸め）。
* 配列と構造体（`struct`・無名のオブジェクト型・タプル）は値型（代入でコピー、関数には参照渡し）。`byref` 引数は呼び出し元の変数を書き換える。
* 実数の文字列化は有効 15 桁（`0.1 + 0.2` は `0.3`）。`Math.round` は四捨五入、`trim` は半角空白のみ除去。
* `try { } catch { resume; }` は文ごとにエラーを無視して次の文へ進む。`catch (e)` の `e` は `code` / `description` / `source` / `rasFile` / `rasLine` を持つ。
* 日付は VBA の `Date` と同じ値（1899-12-30 からの日数）で持つ。`dateAdd` の `m` / `q` / `yyyy` は月末に丸め（1/31 の 1 か月後は 2/28。JavaScript の `setMonth` のように 3/3 へ繰り越さない）、`d` / `h` などは月・年をまたいで繰り越す。結果が 100〜9999 年の外ならエラー 5。`dateSerial` は月・日の範囲外を繰り越し、0〜29 年を 2000 年代、30〜99 年を 1900 年代と読む。1899-12-30 より前の日時は、時刻を日と同じ符号の小数で持つ（1899-12-29 6:00 は `-1.25`）。存在しない日付の文字列（`2026/13/40`）は `cDate` / `isDate` で型の不一致になる。
* `@fast` と `fastMode` / `suspend*` / `status` は実際の `Application` の状態を変更し、終了時（異常終了を含む）に元へ戻す。
* `sleep(ms)` / `waitUntil(...)` は VBA ビルド（§10.4.1）と同じく 20 ms ずつ待ち、その間で `DoEvents` を呼ぶ。表示中のモードレスのフォーム（§14.10.7。プログレスバーのキャンセル ボタンなど）は待機中も操作に応え、`waitUntil` の条件はフォームのイベントで変えた値を読める。`yieldNow()` はその場で `DoEvents` を呼ぶ。`declare` の `Sleep` と `Application.Wait` は Excel と同じく何も処理せずに止まる。プレイグラウンドでページが cross-origin isolated でないときは、待機を空ループで行う。

#### 14.10.5 再現しないもの・制限

* **Excel 起点の呼び出し:** `@on` のイベントハンドラ（ブック・シート・シートの上のコントロール・`WithEvents` の変数）、`@udf`、リボンコールバック、手書き VBA から RAS 関数を呼ぶ経路は起動できない（RAS から手書き VBA を呼ぶのは `Application.Run` 経由で可能）。Excel が起こしたイベントを RAS のハンドラで受け取ることもできない。Excel のないデバッグ実行（§14.10.8）では、プログラムの操作で起きるブック・シートのイベントをランタイムが起こし、`@on` のハンドラを呼び出す。利用者の操作によるイベントは `ras run --event`（§14.13）とテストの `simulate`（§14.12.4）で起こせ、引数のある関数・`@udf` は `ras run --arg` で呼べ、`@udf` は Excel のないデバッグ実行ではセルの数式からも呼ばれる（§14.10.8）。ユーザーフォームは Excel ではなく VS Code に表示して動かす（§14.10.7）。
* **数値の `typeof`:** JavaScript の数値は `Long` と `Double` を区別しない。`typeof` は、静的な型に数値型が 1 つだけ含まれるとき（`double`、`string | double` など）はその型名を返し、それ以外では整数を `"Long"`、それ以外を `"Double"` とする。そのため `int | double` のように数値型を複数含むユニオン型を `typeof` で絞り込むと、VBA ビルドと結果が異なることがある。
* **文字列と `byte[]`:** VBA と同じく代入できる（文字列の UTF-16 のバイト列、0 から）。`cStr` はエラー値を日本語版 Excel と同じく `エラー 2042` にする（テンプレートリテラルは `Error 2042`）。
* **`typeName`・`varType`・`isObject`:** 引数の静的な型が数値型・`string`・`boolean`・`date` のどれか 1 つなら、VBA と同じくその型の名前と番号を返す（`double` の変数が 1 を持っていても `"Double"`・5、`short` は `"Integer"`・2）。オブジェクトの型の値の `isObject` は真。
* **数値型の精度:** `long`・`currency`・`decimal` は倍精度浮動小数点数で表現する（`long` は 2^53 を超えると不正確、`decimal` の `0.1m + 0.2m == 0.3m` は成り立たない）。`float` は倍精度のまま計算する。
* **知らせ（`I0520`）:** 上の違いで結果が VBA と変わりうる箇所を、言語サーバーのヒントと `ras check --target stand-in` で示す: 書式なしで日付を文字列にする箇所（`cStr(d)`、`format(d)`、テンプレートリテラルの `${d}`）、数値の型を複数含むユニオン型の `typeof`、`long` の掛け算・べき乗、`currency` / `decimal` の `==` / `!=`。VBA としては正しいので、警告にはしない。
* **VBA 標準関数:** よく使うもの（文字列・変換・日付・数学・`MsgBox`・`CreateObject`・`Format` の代表的な書式など）は JavaScript で実装している。未対応の関数は呼び出した時点でエラーになる。`Format` の未対応の書式は Excel の `TEXT` 関数に委譲する。ロケール依存の表記（日付の既定書式など）は VBA と一致しないことがある。
* **`CreateObject` / `new`（COM オブジェクト）:** COM アドオン（`ras_com.node`）のある Windows では、実際の COM オブジェクトを作る（Excel が無くても作れる）。COM の無いデバッグ実行（Mac・Linux、および `ras.debug.excel` が `standIn` の Windows）では、`Scripting.FileSystemObject`・`Scripting.Dictionary`・`VBScript.RegExp`・`ADODB.Stream` をランタイムの JavaScript 実装（`ras-scripting.js`）で作る。これ以外の ProgID（`ADODB.Connection`、`WScript.Shell`、`MSXML2.XMLHTTP` など）はエラー 429。JavaScript 実装は日本語版 Windows の動作に合わせている。`ADODB.Stream` の `charset` は `utf-8`・`unicode`（UTF-16 LE）・`unicodeFFFE`（UTF-16 BE）・`shift_jis`・`euc-jp`・`iso-2022-jp` とその別名（`windows-31j` など）、ほかは Node の `TextDecoder` が知っている文字コード（書くときは 1 バイトの文字コードだけ）。ストリームの先頭に書いた UTF-8・UTF-16 のテキストに BOM を付け、先頭から読むテキストの BOM を取り除くのは ADO と同じ。エラーも ADO の番号（3001 引数が不正、3002 ファイルを開けない、3004 書き込めない、3219 その操作はできない、3704 閉じている）。
  * **ファイル:** `FileSystemObject` のファイル・フォルダーの操作（コピー・移動・削除はワイルドカード可）、`File` / `Folder` / `Files` / `Folders`、`TextStream` の読み書き。ドライブ（`drives` / `getDrive`）は未対応。エラーは VBA の番号（53 ファイルが見つからない、76 パスが見つからない、58 既に存在する、62 ファイルの終わり、70 書き込みできない）。
  * **文字コード:** テキスト ファイルは、Windows と同じく ANSI（Shift_JIS、コード ページ 932）で読み書きする。`unicode` / `tristateTrue` を指定すると UTF-16（BOM 付き）。UTF-8 のファイルを ANSI として読むと、Windows と同じく文字化けする。
  * **パス:** Mac・Linux では、`/` に加えて `\` もパスの区切りとして扱う（`folder + "\\data.txt"` のように書いたコードがそのまま動く）。`getParentFolderName` などパスの文字列だけを扱うメソッドは、どちらの区切りも受け付ける。
  * **辞書:** キーの順序、`compareMode`、無いキーを読むと空の値で追加される動作、エラー番号（457、32811）は本物と同じ。
  * **正規表現:** パターンは JavaScript の正規表現として解釈する（VBScript の正規表現の構文はその部分集合にあたる）。`global` / `ignoreCase` / `multiline`、`test` / `execute` / `replace`（`$1`・`$&`）。パターンの誤りはエラー 5017。
* **ファイル番号を使うファイル操作:** `fileOpen` / `printLine` / `lineInput` / `fileGet` などと `dir` / `kill` などの VBA 標準関数は、ランタイムの JavaScript 実装で実際のファイルを読み書きする（§15.3.2）。
* **`declare`（DLL 関数）:** `kernel32` の `Sleep` / `GetTickCount` / `GetTickCount64` / `GetCurrentProcessId` / `QueryPerformanceCounter` / `QueryPerformanceFrequency` のみ代替実装がある。それ以外は警告 `W1410` を出し、呼び出した時点でエラーになる。
* **速度:** Excel へのアクセスはプロセス間 COM 呼び出しになるため、セルを 1 つずつ読み書きするループは VBA ビルドより大幅に遅い。
* **実行中の Excel:** マクロ実行中の状態ではないため、停止中も実行中もユーザーが Excel を操作できる。

#### 14.10.6 Excel のダイアログの監視

COM 呼び出しは、Excel がモーダルダイアログを出している間は戻らない。デバッグ実行中に起きるのは主に次の場合で、Excel は VS Code の後ろにあるため、何もしなければプログラムが固まったように見える。

* セルへの書き込みで動いた手書きの `Worksheet_Change` 等が実行時エラーになった（「実行時エラー」ダイアログ）
* 手書き VBA にコンパイル エラーがあり、イベントや `Application.Run` をきっかけに VBE がダイアログを出した
* 手書き VBA の `MsgBox` / `InputBox`
* Excel 自身の確認（シートの削除、上書き保存、リンクの更新、読み取り専用で開くか、など）

`ras_com.node` は、呼び出しが 0.3 秒以上戻らない間だけ、別スレッドで Excel プロセスのトップレベルウィンドウを調べる（呼び出しが出ていないとき＝ブレークポイントで停止中などは何もしない）。

* **検出:** 対象プロセス（`Application.Hwnd` の持ち主）のウィンドウのうち、クラスが `#32770`（標準ダイアログ）・`NUIDialog`・`bosa_sdm_*`（Office 独自のダイアログ）で、有効なもの。表示状態（`IsWindowVisible`）は条件にしない: Excel がバックグラウンドにあると、実行時エラーのダイアログは作られても描画されないことがある（オーナーとボタンを持つ `#32770` は非表示でも対象にする）。
* **内容の取得:** タイトル、`Static` の文言、`Button` のキャプション・コントロール ID・有効状態を Win32 で読む。子ウィンドウを持たない Office 独自のダイアログは UI Automation で文言とボタン名を読む（読めなければタイトルだけ報告する）。
* **種類の判定はキャプションの文言に頼らない:** ボタンはコントロール ID（`IDOK` / `IDCANCEL` …）とアクセスキー（`&E`、日本語版の `終了(E)`）で識別する。アクセスキー C・E・D を持つ 3〜4 ボタンの `#32770` は VBA の実行時エラー。
* **通知:** 見つけたダイアログは 1 回だけ、`[ras] Excel が…` で始まる 1 行として標準エラーに出す（タイトル・文言・ボタン）。VS Code 拡張はこの行を通知として表示する。Excel が呼び出しを拒否し続けているのにダイアログが見つからない場合（セルの編集中など）は、3 秒後にその旨を 1 回出す。60 秒のタイムアウトで失敗するときは、開いているダイアログをエラーメッセージに含める。

ダイアログの扱いは `launch.json` の `dialogs`（または設定 `ras.debug.dialogs`、環境変数 `RAS_DIALOGS`）で選ぶ。

| 値 | 動作 |
|---|---|
| `notify`（既定） | 通知し、ダイアログを前面に出す（前面化が OS に拒否された場合はタスク バーが点滅する）。応答はユーザーが行う |
| `dismiss` | 通知したうえで、安全に決まる応答があればそれで閉じる（下記）。人が見ていない実行（エージェント・CI）向け |
| `off` | 監視しない |

`dismiss` が選ぶ応答:

| ダイアログ | 応答 |
|---|---|
| VBA の実行時エラー | 「終了」（アクセスキー E）。「デバッグ」は VBE を中断モードに残し、以後の COM 呼び出しが通らなくなるため選ばない |
| `IDCANCEL` / `IDCLOSE` のボタンがある | そのボタン |
| 応答が 1 つしかない（ヘルプを除く。情報メッセージ、コンパイル エラー） | そのボタン。VBE のダイアログ（コンパイル エラー）を閉じた後も呼び出しが戻らない場合は、VBA が中断モードで止まっているので、VBE の「リセット」（コントロール ID 228）を実行して呼び出しを戻す（実行時エラーの「終了」と同じく、VBA の状態はリセットされる） |
| 子ウィンドウを持たない Office 独自のダイアログ | `WM_CLOSE`（キャンセルと同じ扱いになる） |
| それ以外（「はい / いいえ」のように選択が必要なもの） | 閉じない。通知だけ行い、ユーザーの応答を待つ |

ボタンは `BM_CLICK` で押し、閉じなければ `WM_COMMAND` の通知で再試行する（最大 3 回）。値を入力して続行するような応答（`InputBox` への入力など）は行わない。ダイアログを閉じた結果、元の呼び出しはエラー（キャンセルされた操作のエラー 1004 など）で戻ることがある。

#### 14.10.7 ユーザーフォーム

フォームのコードビハインド（§14.11.2）もデバッグ実行の対象になる。デバッグ実行のプロセスは Excel のフォームのイベントを受け取れないため、フォームは Excel には表示せず、**VS Code のパネルに表示する**。コードビハインドは他のモジュールと同じく JavaScript として動き、ブレークポイント・ステップ実行・変数の確認が使える。Excel の操作（セルの読み書きなど）は従来どおり実際の Excel に対して行う。

* **起動:** フォームのコードビハインドの先頭の CodeLens「デバッグ実行」、デザイナーのタイトルバーのボタン、または実行する関数の一覧の `<フォーム名>.show` から、そのフォームを表示して始める。他のモジュールの関数から `frmInput.show()` で表示することもできる。
* **インスタンス:** フォーム名（既定のインスタンス）を最初に参照した時点でインスタンスを作り、モジュール変数を初期化して `Initialize` を起こす。`unload` の後に参照すると、新しいインスタンスを作る（VBA と同じ）。`new フォーム名(...)` で作ったインスタンス（§14.11.9）はそれぞれモジュール変数を持つ。コードビハインドの JavaScript のモジュール変数は 1 組なので、ランタイムはイベントのハンドラ・公開した関数・`on` で付けたハンドラを呼ぶたびに、そのインスタンスの値に入れ替えて呼び、戻ったら元に戻す。
* **表示:** `show()` はモーダル（生成するフォームの `ShowModal` の既定値）、`show(vbModeless)` はモードレスで表示する。モーダル表示はフォームが閉じられる（`hide` / `unload`）まで戻らない。モードレス表示はすぐに戻り、起動した関数が終わった後も、表示中のフォームがすべて閉じられるまでプロセスは終わらない。
* **ホストとの接続:** VS Code 拡張はデバッグ実行のたびに `127.0.0.1` の TCP ポートで待ち受け、その番号を環境変数 `RAS_FORM_HOST` でプロセスに渡す。ランタイムは最初にフォームを表示するときに接続する。生成コードは同期的に動くため、ユーザーの操作を待つ間はワーカースレッドがソケットを受け持ち、メインスレッドは `Atomics.wait` で短い間隔ごとに待つ（その間もデバッガの一時停止は効く）。通信は 1 行 1 つの JSON で、ランタイムがフォームの状態（`show` / `update` / `hide` / `unload`）を送り、拡張はユーザーの操作（フォーカスの移動・入力・クリック・選択・タブの切り替え・閉じるボタン）を返す。`RAS_FORM_HOST` が無い（VS Code の外で実行した）場合、フォームの表示はエラー 429 になる。
  * プレイグラウンド（`web/`）では、ページがホストになる。プログラムを動かす Web Worker がフォームの状態をページに送り、ページは VS Code 拡張と同じフォームのパネルでフォームをページの上に描く。ユーザーの操作は `SharedArrayBuffer` でワーカーに返す（ワーカーは `Atomics.wait` で待つ）。ランタイムには、ソケットの代わりに `hooks.formHost`（`send` / `receive`）として渡す。ページがクロスオリジン分離されていない（`SharedArrayBuffer` を使えない）ブラウザでは、フォームの表示はエラー 429 になる。
* **状態はランタイムが持つ:** コントロールの値・フォーカス・表示状態はランタイムが持ち、パネルはそれを描画するだけである。入力した文字はランタイムに渡してから `Change` を起こし、ハンドラが書き換えた値をパネルに戻す。ハンドラの実行中（ブレークポイントで止まっている間を含む）に続けて入力した文字は失われない（パネルは最後の入力をランタイムが処理するまで、それより古い値で入力欄を上書きしない）。
* **イベント:** 次のイベントを VBA と同じ順序で起こす。ハンドラの呼び出し規則（宣言順・再入の無視・`byref` の引数）は §14.11.2 と同じ。

| きっかけ | イベント |
|---|---|
| インスタンスの作成 | `UserForm.Initialize`（モジュール変数の初期化の後） |
| 表示 | `UserForm.Activate`、タブ順で最初のコントロールの `Enter` |
| フォーカスの移動（クリック・Tab キー・`setFocus()`） | 移る前のコントロールの `BeforeUpdate`（値が変わっていれば）・`AfterUpdate`・`Exit`、移った先の `Enter`。`BeforeUpdate` / `Exit` の `cancel` で取り消すと、フォーカスは移らず、そのクリックや入力も行われない |
| 入力（`TextBox` / `ComboBox`） | `Change`（1 文字ごと） |
| クリック | `CommandButton` などの `Click`。`CheckBox` / `OptionButton` / `ToggleButton` は値を変えて `Change` と `Click`（同じグループの `OptionButton` は `false` になり `Change`）。`tripleState` が `true` の `CheckBox` / `ToggleButton` は Excel と同じく `false` → `null` → `true` → `false` の順に変わる（`OptionButton` では `tripleState` は効かない） |
| リストの選択（`ComboBox` / `ListBox`） | `Change`、`Click` |
| `SpinButton` の矢印 | 値を `smallChange` だけ動かして `Change`、`SpinUp` / `SpinDown` |
| `ScrollBar` / `MultiPage` / `TabStrip` の操作 | `Change` |
| ダブルクリック | `DblClick` |
| キーを押す・離す | フォーカスのあるコントロール（無ければフォーム）の `KeyDown`、文字を入力するキー（Enter・Backspace・Esc・Ctrl+英字を含む）では `KeyPress`、入力（`Change`）、`KeyUp`。`KeyDown` の `keyCode.value` を 0 にするとその `KeyPress` と入力を、`KeyPress` の `keyAscii.value` を 0 にするとその入力を取り消す（テキストを元に戻す）。`keyAscii.value` を別の文字にすると、その文字を入力する。IME の変換中のキーでは起こさない |
| マウスのボタンを押す・離す | コントロール（コントロールの外ならフォーム）の `MouseDown`・`MouseUp`（`button` は左 1・右 2・中央 4、`shift`、コントロールの左上からの位置をポイントで）。クリックではその後に `Click` |
| Enter / Esc キー | `default` / `cancel` が `true` の `CommandButton` の `Click` |
| 閉じるボタン（パネルの ✕、パネルのタブを閉じる） | `UserForm.QueryClose`（`closeMode` = `vbFormControlMenu`）。`cancel` に 0 以外を入れると閉じない（タブを閉じた場合はパネルを開き直す）。閉じるときは `UserForm.Terminate` |
| `unload(this)` | `UserForm.QueryClose`（`closeMode` = `vbFormCode`）、`UserForm.Terminate` |

  `on` でコントロールに付けたハンドラ（§12.2.3）は、そのコントロールの `@on` のハンドラの後に、付けた順に呼ぶ（フォームが起こす `Enter` / `Exit` / `BeforeUpdate` / `AfterUpdate` を除く）。フォームを閉じると外れる。

  コードでプロパティを変えたときも、VBA と同じく `Change` などが起きる（`text`・`value`・`listIndex` の変更）。`MouseMove`・ドラッグ＆ドロップ・`Deactivate` は起こさない。キーの既定の動作（カーソルの移動・リストの選択など）はパネルがそのまま行うので、`keyCode.value` を 0 にしても取り消せるのはテキストの入力だけ。
* **エラー:** ハンドラで捕捉されなかったエラーは、VBA ビルドの RAS エラーダイアログ（`RAS_EventError`）と同じく実行を止めない。エラーの内容と RAS の位置をデバッグ コンソールとフォームのパネルに表示し、次の操作を待つ。エラーで止めたい場合は、VS Code のブレークポイントの「捕捉された例外」を有効にする。
* **MSForms のオブジェクト:** フォーム（`caption`・`width` / `height`・`backColor`・`font`・`controls`・`activeControl`・`show` / `hide`）と組み込みのコントロール（§14.11.1）の主なプロパティとメソッドを JavaScript で実装している（`text` / `value`、`caption`、`enabled` / `visible` / `locked`、位置と大きさ、色とフォント、`ComboBox` / `ListBox` の `addItem` / `removeItem` / `clear` / `list` / `column` / `listIndex` / `listCount` / `selected` / `multiSelect`、`MultiPage` の `pages` / `selectedItem`、`TabStrip` の `tabs`、`Image` などの `picture`・`mouseIcon` と `loadPicture`）。初期値は `.form.json` から読む（`list` / `selectedIndex` を含む）。未実装のメンバーはエラー 438、`controls.add` などの未対応の操作はエラー 445 になる。
* **見た目:** パネルは Windows の既定の色（システム カラー）とフォントでフォームを描く。座標と大きさはポイント単位で、Excel のフォームとおおむね同じ配置になるが、コントロールの描画（枠の形、リストの行の高さ、`ComboBox` のドロップダウンなど）はブラウザーのものであり、Excel とは一致しない。
* **再現しないもの:** Excel と VS Code の間のモーダル（モーダル フォームの表示中も Excel や VS Code の他の部分は操作できる。デバッグ実行の他のフォームは操作できない）、`StartUpPosition`、ユーザーによるフォームのサイズ変更、カスタム コントロール。フォームの `zoom` はコントロールの拡大縮小、`scrollBars` / `keepScrollBarsVisible` / `scrollWidth` / `scrollHeight` / `scrollLeft` / `scrollTop` はパネルの中のスクロールとして表示する。
* **セルとの連動:** `rowSource` のある `ComboBox` / `ListBox` は、フォームを読み込むときに Excel のそのセル範囲から項目を読む。`controlSource` のあるコントロールは、フォームを読み込むとき（`Initialize` の前）にそのセルの値を表示し、ユーザーが変えた値が確定するとき（`BeforeUpdate` の後、`AfterUpdate` の前）にセルへ書き込む。読み書きできなかったときは、デバッグ コンソールに表示して続ける。

#### 14.10.8 Excel のないデバッグ実行（Excel 互換レイヤー）

Excel を COM で操作できない環境でも、Excel を操作するプログラムをデバッグできるようにする。Excel の代わりに **`ras.toml` の `workbook` のブックをファイルとして読み込み**、プログラムはそのブックのセルを読み書きする。数式は xljs（`cool0707/xljs`）が使っている GridCraft の計算エンジン（spreadsheet-core の `gridcraft/`。日本語版 Excel に合わせた変更を含む）で計算する。

* **構成:** Node アドオン `ras_book.node`（`crates/ras-book`）がブックを持つ。ブックの読み書きは spreadsheet-core（umya-spreadsheet のフォーク。xljs と同じブランチ `main`。xljs と RAS が共有する読み書きはここにまとめてある: spreadsheet-core の README）、計算は GridCraft で行い、その部分は `crates/ras-workbook` にある（計算エンジンがブックを読み書きする部分は、xljs と共有する spreadsheet-core の `spreadsheet-calc`）。Excel のオブジェクト モデル（`Application`・`Workbooks`・`Workbook`・`Worksheets`・`Worksheet`・`Range`・`Names`・`WorksheetFunction`）は `ras-excel.js` が JavaScript で実装する。生成コードは COM のときと同じ `$rt.get` / `$rt.put` / `$rt.call` で呼ぶため、ビルドの出力は変わらない。
* **使う条件:** ランタイムは環境変数 `RAS_BOOK_ADDON` でアドオンを受け取り、COM アドオン（`RAS_COM_ADDON`）が無いとき、または COM アドオンはあるが Excel がインストールされていないとき（`Excel.Application` の ProgID が登録されていない）に互換レイヤーを使う。VS Code 拡張の設定 `ras.debug.excel`（`launch.json` の `excel`）が `auto`（既定）なら Windows では Excel、それ以外では互換レイヤー、`standIn` なら Windows でも互換レイヤー、`excel` なら Excel だけを使う。プログラムが最初に Excel のオブジェクトを使った時点でブックを読み込み、その旨をデバッグ コンソールに表示する。`workbook` が未指定なら空のブック（シート 1 枚）で実行する。
* **計算:** Excel の自動計算と同じく、セルを書き換えると、次に値を読む前にそのセルに依存する数式を計算し直す。ブックを開いたときは保存されている計算結果を使い、結果の保存されていない数式と `NOW` / `RAND` のように毎回変わる数式だけを計算する。エンジンに無い関数（手書き VBA のユーザー定義関数、アドインの関数）・ほかのブックへの参照・データテーブルを含む数式は計算せず、保存されている値をそのまま使う（xljs の `book.calculate()` と同じ扱い。xljs の `docs/design/calc-design.md`）。
* **`@udf`:** セルの数式（ブックにあるものと、プログラムが書き込むもの）から、プロジェクトの `@udf` の関数を呼ぶ。Excel と同じく、引数の値が変わったときにだけ呼び直す（同じセルの同じ引数の呼び出しは前の結果を使う）。関数が `Application.Volatile` を呼ぶと、Excel の揮発性の関数と同じく、ブックが計算するたび（どこかのセルを書き換えたとき、`Calculate`）にそのセルを計算し直す。`CalculateFull` はすべての関数を呼び直す。ブックを開いたときは保存されている値を使う。参照の引数は、1 つの値の型（`string`・`boolean`・数値の型・`Date`）の引数には左上のセルの値を VBA と同じく変換して渡し、それ以外の型（`Excel.Range`・`any` など）には `Range` を渡す。配列（配列定数・配列の結果）は 1 から始まる配列で渡す。関数が実行時エラーを起こすと、Excel と同じくその呼び出しは `#VALUE!` になる。関数の中では `Application.Caller`・`Application.ThisCell` が数式のセルを返す。関数は計算の合間に呼ぶため、関数の中でまだ計算していない数式のセルを読むとエラー値になる（関数が使う値は引数で渡す）。手書き VBA の関数は呼べない（上の「計算」）。
* **セルの外の数式からの `@udf`:** 条件付き書式の数式、入力規則の数式、`Evaluate`（`[...]`・`WorksheetFunction` も）、ほかのブックを参照する数式（`UpdateLink` / `ChangeLink` で計算し直すもの）も、セルの数式と同じく `@udf` の関数を呼ぶ（名前の定義を通したものも）。結果はセルの数式と同じところに保持し、同じセル・同じ引数の呼び出しは呼び直さない。引数の値（引数に渡したセルの値）が変わったとき、揮発性の関数はブックが計算したとき、`CalculateFull` のあとに呼び直す。
  * `Evaluate` と `Range.DisplayFormat` は、Excel と同じく、関数を実行してからその値で結果を返す（関数は `Evaluate` の呼び出しの途中で動く。関数の中から `Evaluate` を呼んでもよい）。関数の中の `Application.Caller` は、数式を評価したセル（`Evaluate` ではシートの A1。Excel ではエラー値）。
  * 条件付き書式は、関数がエラーを起こした・エラー値を返したときは、エラー値の数式と同じく書式を付けない。関数が自分の決める書式（そのセルの `DisplayFormat`）を読むと、その時点では書式の付いていない状態が見える（呼び出しは繰り返さない）。色・アイコンでの並べ替えとフィルター（`Range.Sort`・`AutoFilter`）は、関数を実行してから行う。
  * 実行モード（§14.10.11、エディタのシートパネル）では、要求に答える前に、条件付き書式と入力規則が呼ぶ関数を実行する。RAS on web は、その結果でシートを描く。入力規則の数式が関数を呼ぶセルに入力すると、入力した値をセルに入れた状態で関数を実行し、規則に合わなければ入力を取り消してメッセージを出す（Excel と同じ結果）。
  * プログラムを動かしていないときのシートの表示（`ras book view`、エディタのシートパネルが描くブックのファイル、実行モードでないときの RAS on web）と `ras book edit` は関数を実行できず、これらの数式の呼び出しは `#NAME?` になる（条件付き書式は付かず、「ユーザー設定」の入力規則は入力を拒む）。
* **手動計算:** `Application.Calculation` を手動（`xlCalculationManual`）にすると、Excel と同じく計算を止める。セルを書き換えても数式は計算し直さず、`Calculate`（`Application` / `Workbook` / `Worksheet` / `Range`。どれも待っている数式をすべて計算する）を呼んだときと、自動に戻したときに計算する。`CalculateFull` はすべての数式を計算し直す。手動の間も、セルに入れた数式そのものは入れた時点で 1 回計算する（動的配列の数式はその場でスピルする。それを参照する数式は計算しない）。計算方法はブックの設定（`calcPr`）として持ち、「表示桁で計算する」で保存されたブックはその精度で計算する。`fastMode()` / `suspendCalc()`（§10）の間も同じ。計算方法が手動で保存されているブックをプロジェクトのブックとして読み込むと、Excel がそのブックを最初に開いたときと同じく手動で始まり、その旨をデバッグ コンソールに表示する。保存するブックには計算方法を書き込み、手動のときは `CalculateBeforeSave` が `True`（既定）なら保存の前に計算する。
* **値:** COM のときと同じ対応にする（§14.10.3）。セルの表示形式が日付なら `Value` は日付、`Value2` は数値（時刻だけの `h:mm`・`[h]:mm:ss`・`mm:ss` や曜日だけの `aaa` のように、年・月・日・元号のどれも表示しない形式では、Excel と同じく `Value` も数値）。日付や時刻を入れたセルの `Formula` は、その数値の文字列（`46024`）。`Value` に文字列を入れると Excel にセルへ入力したときと同じく読み取る（`"123"` は数値、`"2026/3/4"` は日付になり表示形式 `yyyy/m/d` が付く、`"=A1*2"` は数式、先頭の `'` は文字列）。表示形式が文字列（`@`）のセルはそのまま文字列になる。日付を入れたセル、`TODAY()` や日付のセルを参照する数式（`=A1+1`）を入れたセルには、Excel と同じく日付の表示形式を付ける。セルのエラー値は `CVErr` の番号（`#N/A` は 2042）。
* **数式:** `Formula` は動的配列の無い Excel の数式として書き込む（範囲を 1 つの値として使う箇所は暗黙の共通部分）。`Formula2` は動的配列の数式としてスピルする。複数のセルに 1 つの数式を入れると、相対参照をセルごとにずらす。`FormulaR1C1` の読み書き、`Range.Copy Destination:=` での数式の相対参照の移動にも対応する。
* **対応するメンバー:** `Range` の `Value` / `Value2` / `Formula` / `Formula2` / `FormulaR1C1` / `Text` / `NumberFormat` / `HasFormula`、`Cells` / `Item` / `Rows` / `Columns` / `Range` / `Offset` / `Resize` / `End` / `CurrentRegion` / `EntireRow` / `EntireColumn` / `Areas` / `Address` / `Count` / `Row` / `Column`、`Left` / `Top` / `Width` / `Height`（位置と大きさ。下記）、`ClearContents` / `Clear` / `ClearFormats` / `Copy` / `Cut` / `PasteSpecial` / `Insert` / `Delete` / `FillDown` / `FillRight` / `Sort` / `RemoveDuplicates` / `AutoFilter` / `AdvancedFilter` / `SpecialCells` / `Find`（ワイルドカード `*` / `?` / `~` も）/ `FindNext` / `FindPrevious` / `Select` / `Activate`、`For Each`、書式（下記）。`Worksheet` の `PageSetup`（下記）/ `Name` / `CodeName` / `Index` / `Visible` / `Cells` / `Range` / `Rows` / `Columns` / `UsedRange` / `Activate` / `Delete` / `Move` / `Copy`（同じブックの中と、別のブック・新しいブックへ。下記）/ `Paste` / `Sort` / `AutoFilter` / `AutoFilterMode` / `FilterMode` / `ShowAllData` / `Evaluate`。`Worksheets.Add`、`Workbooks.Add` / `Open`、`Workbook.Save` / `SaveAs` / `Close`、`Names.Add`、`Application.Intersect` / `Union` / `Evaluate` / `ActiveSheet` / `ActiveCell` / `Selection` / `Calculation` / `Calculate` / `CutCopyMode`。`WorksheetFunction` はエンジンにある関数（約 490）をすべて呼べる。エラー値になる場合、`WorksheetFunction.X` はエラー 1004、`Application.X` はエラー値を返す。
* **複数の領域:** `Union`、`SpecialCells`、`Range("A1:B2,D4")` は複数の領域からなる範囲を返す。`Areas`・`Count`・`Address`・`For Each`・`EntireRow` / `EntireColumn`・`Offset` と、値・数式・書式の書き込み、`Clear`、`Delete`、`Copy`（行または列のそろった領域）は、すべての領域を対象にする。値の読み取りと `Rows` / `Columns` / `Resize` などは、Excel と同じく最初の領域だけを見る。
* **セルの挿入・削除:** `Range.Insert` / `Range.Delete` は、行全体・列全体と、セル単位（`xlShiftDown` / `xlShiftToRight` / `xlShiftUp` / `xlShiftToLeft`。省略すると Excel と同じく範囲の形で決める）に対応する。Excel と同じく、セルと一緒に書式・結合セル・フィルター・入力規則と条件付き書式の範囲・テーブルが移動し、ブック全体の数式と名前の参照を付け替える（削除されたセルへの参照は `#REF!`）。挿入したセルは上または左のセルの書式を引き継ぐ（`CopyOrigin` が `xlFormatFromRightOrBelow` なら下または右）。Excel が拒否する操作（空でないセルをシートの外へ押し出す、配列数式・結合セル・テーブルを分断する）はエラー 1004。**変数に入れた `Range` は、Excel と違って挿入・削除に追従しない**（`rows(1).insert()` の後も、`const r = ws.range("A5")` の `r` は A5 のまま）。
* **クリップボード:** 対応するのは、Excel の中での切り取り・コピー・貼り付けだけである（ほかのアプリケーションとの受け渡しはしない）。`Range.Copy` / `Range.Cut`（コピー先の有無とも）、`Worksheet.Paste`、`Range.PasteSpecial`（`xlPasteAll` / `xlPasteValues` / `xlPasteFormulas` / `xlPasteFormats` / `xlPasteValuesAndNumberFormats` / `xlPasteFormulasAndNumberFormats` / `xlPasteAllExceptBorders` / `xlPasteColumnWidths` / `xlPasteValidation`、`Operation`、`SkipBlanks`、`Transpose`）、`Application.CutCopyMode`。
  * コピー元は Excel と同じく範囲そのものを覚えておき、貼り付ける時点の内容を、書式・結合セルとともに貼り付ける。コピーした数式は相対参照をずらす。切り取ったセルの数式は参照先を変えず、切り取ったセルへの参照は（ほかのシートからのものも）移動先に追従する。
  * 貼り付け先がコピー元の整数倍の大きさなら繰り返して貼り付け、そうでなければ左上のセルから 1 回貼り付ける。フィルターで隠れている行はコピーしない。貼り付けた範囲が選択範囲になる。
  * コピー・切り取りの最中の `Range.Insert` は、Excel と同じく「コピーしたセルの挿入」になる（切り取った行・列を同じ並びの中に挿入すると、元の場所は詰まる）。
  * Excel と同じく、セルの値や書式を変更するとコピー・切り取りは解除される（`CutCopyMode` は 0 に戻り、その後の `PasteSpecial` / `Paste` はエラー 1004）。コピーしたものの貼り付けでは解除されない。切り取ったものは 1 回貼り付けると解除される。
  * 別のブックへは、値または数式と表示形式だけを貼り付ける（その他の書式は移らない。`Operation` / `Transpose` はエラー）。コメントだけの貼り付け（`xlPasteComments`）はエラー 1004。入力規則だけの貼り付け（`xlPasteValidation`）は、貼り付け先の入力規則を、コピー元の範囲の入力規則に置き換える（同じブックの中）。`Range.Clear` は入力規則も消す（`ClearContents` / `ClearFormats` は残す。Excel と同じ）。
* **並べ替え・フィルター:**
  * `Range.Sort`（キーは 3 つまで、`Header`、`MatchCase`、`Orientation`）と `Worksheet.Sort`（`SortFields.Add` / `Add2` / `Clear`、`SetRange`、`Header`、`Apply`）。順序は Excel と同じ（数値、文字列、`FALSE`、`TRUE`、エラー値の順。空のセルは昇順でも降順でも最後）。数式は相対参照をずらし、書式もセルと一緒に動く。非表示の行は動かさない。文字列はふりがなではなく文字そのもので比べる。`SortFields.Add` の `SortOn` で、セルの色（`xlSortOnCellColor`）・フォントの色（`xlSortOnFontColor`）・条件付き書式のアイコン（`xlSortOnIcon`）でも並べ替える。色は `SortField.SortOnValue.Color`（設定しなければ塗りつぶしなし・自動の色）、アイコンは `SortField.SetIcon`（`Workbook.IconSets(…).Item(…)`。設定しなければアイコンの無いセル）で指定し、Excel と同じく、それを表示しているセル（条件付き書式が付けた色・アイコンを含む）の行が上（`xlDescending` なら下）に移り、ほかの行は順序を保つ。フォントの色は、自動の色を黒（0）とみなす。`SortOn` / `Order` に範囲外の値を指定するとエラー（`Add` では 1004、プロパティでは 5）、値で並べ替えるキーの `SortOnValue` と、アイコン以外のキーへの `SetIcon` は 1004。ユーザー設定リストによる並べ替え（`CustomOrder`）と `xlSortTextAsNumbers` は未対応（1004）。並べ替えの設定はブックに保存しない（Excel は `sortState` として保存する）。
  * `Range.AutoFilter`: 比較（`"=東京"`、`">=10"`、`"<>"`、ワイルドカード `*` `?`）とその `xlAnd` / `xlOr`、値の一覧（`xlFilterValues`）、上位・下位（`xlTop10Items` / `xlBottom10Items` / `xlTop10Percent` / `xlBottom10Percent`）、セルの色（`xlFilterCellColor` と `Criteria1` の色、`xlFilterNoFill`）、フォントの色（`xlFilterFontColor`、`xlFilterAutomaticFontColor`）、アイコン（`xlFilterIcon` と `Workbook.IconSets(XlIconSet).Item(番号)`、`xlFilterNoIcon`）。色とアイコンは、Excel と同じくセルが表示しているもの（条件付き書式が付けた色・アイコンがあればそれ、無ければセル自身の書式）で比べ、フォントに色を付けていないセル（テーマの文字色を含む）は「自動」になる。等しいかどうかは Excel と同じくセルの表示と比べ、大小は値で比べる。`Worksheet.AutoFilterMode` / `FilterMode` / `ShowAllData` / `AutoFilter`（`Range`、`Filters(i).On`）。`FilterMode` は、Excel と同じくテーブル（`ListObject`）のフィルターで行を絞り込んでいても `True`、`ShowAllData` はテーブルのフィルターも解除する（ボタンは残す）。フィルターの条件はブックに保存する（色・アイコンのフィルターは、Excel が書く `colorFilter` とスタイルの `dxf`、`iconFilter` の形）。Excel と同じく、フィルターを掛けたあとにセルの値や色を変えても行の表示は変わらず、保存のときにも掛け直さない（保存したブックの行の表示は、実行中のまま）。動的なフィルター（`xlFilterDynamic`）と、色・アイコンでの並べ替えは未対応。
  * `Range.AdvancedFilter`: 検索条件範囲（見出しの下の各行が OR、行の中が AND。文字列は前方一致）、`xlFilterInPlace` / `xlFilterCopy`（抽出範囲の見出しで列を選べる）、`Unique`。数式による条件は未対応。
  * `Range.RemoveDuplicates`、行・列の `Hidden`、`Range.SpecialCells`（`xlCellTypeVisible` / `xlCellTypeConstants` / `xlCellTypeFormulas` / `xlCellTypeBlanks` / `xlCellTypeLastCell`。見つからなければ Excel と同じくエラー 1004）。`SUBTOTAL` / `AGGREGATE` は、フィルターで隠れた行（関数番号によっては非表示にした行）を除いて計算する。
* **ウィンドウ:** ブックごとに 1 つのウィンドウ（`Workbook.Windows`（`Count`・`Item`・`For Each`）、`Application.ActiveWindow`・`Application.Windows`）。`Window` が示すのは作業中のシートの表示で、ブックがシートごとに持つ表示の設定（`sheetView`）を読み書きし、ブックに保存する（Excel と同じ）。日本語版 Excel 2021 と、業務の報告書 20 冊の全シートで突き合わせた。
  * `Zoom`（10〜400。範囲外は 1004。`True`（選択範囲に合わせる）は Excel が必要）、`View`（`xlNormalView` / `xlPageBreakPreview` / `xlPageLayoutView`。表示ごとに倍率を持ち、初めての改ページ プレビューは 60%）、`DisplayGridlines`・`DisplayHeadings`・`DisplayZeros`、`FreezePanes`（`True` は分割の位置（`SplitRow` / `SplitColumn` を四捨五入）か、無ければアクティブ セルの左上で固定する。`False` は、分割を固定したものなら分割に戻し、ほかは外す）・`Split`（`True` はアクティブ セルの左上で分割する。`False` は分割も固定も外す）・`SplitRow`・`SplitColumn`（表示している左上のセルから数える。行・列の途中で分割していれば、その分を小数で）・`SplitVertical`・`SplitHorizontal`（分割の上・左の高さ・幅（ポイント））、`ScrollRow`・`ScrollColumn`（ウィンドウ枠を固定していれば、スクロールする側の最初の行・列）・`SmallScroll`、`ActiveSheet`・`ActiveCell`・`Selection`・`RangeSelection`、`Caption`（既定はブックの名前）、`Activate`・`Close`。固定していない分割も、Excel 2021 と同じ形でブックに保存する（`pane` の `xSplit` / `ySplit` は、見出しを含むウィンドウの左上から分割線までの 1/20 ポイント。行の高さ・列の幅・倍率と、Excel 2021 が既定のフォント（游ゴシック 11）で描く見出しの大きさ（50・75・85・100・150・200% で測ったもの。その間は比例）から求め、読むときはその逆。行見出しの幅は表示している先頭の行の番号の桁数（3 桁以上）で決める）。`DisplayWorkbookTabs`・`TabRatio`・`WindowState` などは値を覚えるだけ。位置と大きさ（`Width` など）、`NewWindow` は扱えない。
  * 開いたときのシートは、ブックが保存したときのシート（`activeTab`。非表示なら最初の表示されているシート）。シートを切り替えると、ブックにそのシートを開いたときのシートとして記録する。
  * 選択範囲とアクティブ セルはシートごとに持つ。シートを選ぶと、そのシートの前の選択（初めてならブックに保存されたもの）に戻る。`Select`・`Activate` で選んだものはブックに記録し、保存する。`Range.Activate` は、選択範囲の中のセルなら選択範囲を残し、外のセルならそのセルだけを選ぶ。選んだセルが見えるようにスクロールすることはしない（Excel はウィンドウの大きさに応じてスクロールする）。
* **外部リンク:** `Workbook.LinkSources(xlExcelLinks)` は、ブックを開いたファイルの外部リンク（`xl/externalLinks/`）の参照先のブックを Excel と同じパス（Excel 2021 がリンクの横に書く絶対パス（`alternateUrls` の `absoluteUrl`）があればそれ。`file:///\\サーバー\…` は UNC パス、相対パスはブックのフォルダーから、ルートからのパスはブックのドライブの上）で、1 から始まる配列で返す（無ければ `Empty`）。ほかの種類（`xlOLELinks` など）は `Empty`。リンクの一覧は、開いたときのファイルではなく、ブックが今持つリンク（解除・変更の後のもの）。
  * ほかのブックを参照する数式（ファイルでは `[1]Sheet1!A1`）は、保存されていた値を持ち（エンジンは計算しない）、数式もファイルのセルに残して、保存するとそのときの値と一緒に書く。`Range.Formula` は、参照先のブックを閉じているときの Excel と同じく `='C:\フォルダー\[元.xlsx]Sheet1'!A1` の形（フォルダーが分からないとき（バイト列から開いたブック）は `=[元.xlsx]Sheet1!A1`）。値や数式を書き込んだセル・クリアしたセルでは数式が無くなる。ほかのブックを参照する名前を使う数式も同じ（計算しない）。
  * `BreakLink(name, xlExcelLinks)`（`name` は `LinkSources` の返すパスか、ファイル名だけ）: そのブックを参照する数式（名前を通して参照するもの、ほかのリンクも参照するもの、配列数式のセルすべてを含む）が、数式全体で今の値になる。参照する名前は `#REF!` を参照する（Excel 2021 で測った。ただし同じ実行の中で `ChangeLink` で変えたリンクでは名前は残る）。数式からも名前からも参照されなくなったリンクはファイルから無くなり（`externalReferences`・リレーションシップ・パート・コンテンツの種類）、後ろのリンクの番号（`[2]` → `[1]`）を数式と名前で付け直す。無いリンクはエラー 1004（メッセージは Excel と同じく既定のもの）。
  * `ChangeLink(name, newName, xlExcelLinks)`: 数式と名前が `newName`（ブックのフォルダーからのパス）を参照し、値をそのブックから読み直す（ブックが無ければ `#REF!`。それを参照する数式も計算し直す）。すでにリンクしているブックなら 1 つのリンクにまとめ、そうでなければ変えたリンクは最後のリンクになる（Excel と同じ）。リンクのパートには、新しいパス（ブックと同じフォルダーなら名前だけ、ほかは `file:///` の絶対パス。Excel 2021 の書く絶対パスがあればそれも）と、読み直した値を書く。無いリンクは 1004「Workbook クラスの ChangeLink プロパティを取得できません。」。
  * `UpdateLink(name, xlExcelLinks)`: 値をリンク先のブックから読み直す（名前を省略するとすべてのリンク）。数式は、参照するセルの値（範囲は配列定数）に置き換えてエンジンで計算する（参照どうしの順番に関係なく、変わらなくなるまで計算し直す）。ほかのリンクの参照は、リンクのパートが持つ値（`sheetDataSet`）を使う。読んだ値はリンクのパートにも書く。リンク先のブックが開いていても、そのファイルの内容を読む（保存していない変更は読まない）。無いリンクは 1004「Workbook クラスの UpdateLink プロパティを取得できません。」。
  * `LinkInfo(name, xlLinkInfoStatus)`: `xlLinkStatusOK`（0。この実行で読み直した）・`xlLinkStatusMissingFile`（1。ファイルが無い）・`xlLinkStatusOld`（3。開いてから読み直していない）、無いリンクは `#VALUE!` のエラー値。ブックのリンクのほかの情報（`xlUpdateState` など）は `#N/A`（Excel 2021 と同じ）。
  * OLE・DDE のリンクは扱えない。数式の参照を `ChangeLink` で付け替えるのはセルと名前だけで、グラフの系列・条件付き書式・入力規則の参照は変えない。
* **ハイパーリンク:** `Worksheet.Hyperlinks` / `Range.Hyperlinks`（`Count`・`Item`・`For Each`・`Add`・`Delete`）、`Hyperlink`（`Address`・`SubAddress`・`ScreenTip`・`TextToDisplay`・`Name`・`EmailSubject`・`Range`・`Type`・`Follow`・`Delete`）、`Range.ClearHyperlinks`、`Workbook.FollowHyperlink`。ハイパーリンクはファイルと同じくセルに持ち（ブックに保存する）、セルの挿入・削除で一緒に動く。
  * `Hyperlinks.Add`: Excel と同じく、`Anchor` の範囲に 1 つのリンクを付ける（複数の領域なら領域ごとに 1 つ。返すのは最後の領域のリンク）。同じ範囲のリンクは置き換え、範囲が重なるだけのリンクは残す（両方のリンクがあるセルの `Hyperlinks.Count` は 2）。`TextToDisplay` があれば最初のセルに入力し、無ければ最初のセルが空のときだけアドレスを入力する（`Change` が起きる）。Excel の「ハイパーリンク」スタイルと同じく、範囲のすべてのセルに下線と色（`#0563C1`）を付ける。セル範囲のリンク（`Range.Hyperlinks`、`Delete`・`ClearHyperlinks` で消えるもの）は Excel と同じく、範囲を含むか範囲の中にあるリンクで、範囲と一部だけ重なるリンクは含まない。消すときはリンクごと消える。図形のハイパーリンクは作れない。
  * `Follow`: ブックの中の場所（`SubAddress`。アドレスが無いか、このブックのファイル）なら、その範囲を選択する（シートの切り替えと `SelectionChange` が起きる）。それ以外のアドレス（URL・ほかのファイル）は開かず、開く旨をデバッグ コンソールに表示する。続いてリンクのあるシートの `FollowHyperlink` とブックの `SheetFollowHyperlink` を起こす（下の表）。`Workbook.FollowHyperlink` は場所への移動だけで、イベントは起こさない。
  * `Hyperlinks.Delete` / `Hyperlink.Delete` はリンクと下線・色を取り除き、`ClearHyperlinks` はリンクだけを取り除く（表示はそのまま）。`Clear` はリンクも取り除き、`ClearContents` は残す。
  * 並べ替え・切り取り・コピーでは、ハイパーリンクは動かない（コピーもされない）。アドレスと場所の両方を持つリンク（ほかのブックのセルへのリンクなど）は、両方を保つ（`Address` と `SubAddress`）。
* **メモ（コメント）:** `Range.AddComment`・`Range.Comment`（範囲の左上のセルのメモ。無ければ `Nothing`）・`Range.ClearComments`、`Worksheet.Comments`（`Count`・`Item`・`For Each`。行の順）、`Comment`（`Text`・`Author`・`Visible`・`Delete`・`Next`・`Previous`・`Parent`）。メモはファイルと同じくシートに持ち（Excel の「メモ」、従来のコメント。`comments1.xml` と VML の枠）、保存したブックに入るので、`ras book view`（セルの赤い三角とメモ）・`ras book dump`（シートの概要の「メモ:」）で確かめられる。セルの挿入・削除で一緒に動く。
  * `AddComment(text)`: 左上のセルにメモを付ける。作成者は `Application.UserName`。メモのあるセルには付けられない（Excel と同じくエラー 1004）。
  * `Comment.Text(text, start, overwrite)`: 引数が無ければメモの文字列を返す。`text` だけなら全体を置き換え、`start` があればその文字の位置に挿入する（`overwrite` が `true` なら上書き）。`Visible` はメモを常に表示するかどうかで、ブックに保存する。
  * メモの枠は、Excel と同じく `Shapes` のほかの図形とコントロールの後に、メモを作った順に入る（`Type` は `msoComment`（4）、`Visible` はメモを常に表示するかどうか。`Comment.Shape` も同じもの）。名前は枠の VML のシェイプ番号による `Comment N`（`_x0000_s1030` なら、1024 ずつの区切りの中の番号で `Comment 6`）で、新しいメモはシートの VML の最も大きい番号の次になる（消したメモの番号は使わない）。`Left`・`Top`・`Width`・`Height`・`TopLeftCell`・`BottomRightCell` は、ファイルのメモは VML の枠の位置（`x:Anchor`）、新しいメモは Excel が置く位置（セルの 1 つ右の列の左から 15 ピクセル、セルの上端の 10 ピクセル上（1 行目では 2 ピクセル下）、128 × 79 ピクセル）。Excel と同じく、枠は行の高さ・列の幅を変えても動かず、セルの挿入・削除ではメモのセルが動いた分だけ動く（削除した最初の行・列より上・左には行かない）。ファイルに枠の位置の無いメモはエラー 1004。枠の書式は読まない。
  * 並べ替え・切り取り・コピーでは、メモは動かない（コピーもされない）。
* **スレッド形式のコメント:** `Range.AddCommentThreaded(Text)`・`Range.CommentThreaded`（無ければ `Nothing`）・`Worksheet.CommentsThreaded`（`Count`・`Item`・`For Each`。行の順）と `CommentThreaded`。Microsoft 365 の Excel のオブジェクト（Microsoft のドキュメントの仕様）に合わせている。確認に使っている Excel 2021 は VBA からスレッド形式のコメントを使えない（`AddCommentThreaded` が実行時エラー 1004）ため、実機との突き合わせはしていない。
  * `AddCommentThreaded(text)`: 左上のセルにコメントを付ける。作成者は `Application.UserName`、日時は現在。コメントかメモのあるセルではエラー 1004（メモの `AddComment` も、コメントのあるセルではエラー 1004）。
  * `CommentThreaded`: `Text([Text])`（引数を書くと本文を書き換える）、`Author`（`Name`・`UserID`・`ProviderID`）、`Date`（コンピューターの時刻）、`Resolved`（解決済み。代入できる）、`AddReply(Text)`（返信を足して、その返信を返す。返信に対して呼んでも、同じスレッドの返信になる）、`Replies`（返信の `Count`・`Item`・`For Each`）、`Parent`（コメントはセル、返信はコメント）、`Next` / `Previous`、`Delete`（コメントは返信ごと、返信はその返信だけ）。無くなったコメントのメンバーはエラー 424。
  * `Range.ClearComments` は、メモとスレッド形式のコメントの両方を消す。`Worksheet.Comments`（メモ）には、スレッド形式のコメントは入らない。
  * ブックに保存する: Microsoft 365 が書く形（`xl/threadedComments/threadedComment<n>.xml` と作成者の `xl/persons/person.xml`）で書き、スレッドを扱えない Excel が代わりに表示するメモ（作成者が `tc={id}` で、「[スレッド化されたコメント]」から始まり、コメントと返信の本文を並べたもの）も Excel と同じく書く。メンション（@）は Microsoft 365 と同じく本文の `@名前` の位置（UTF-16 の文字数）と作成者（`xl/persons/person.xml`。いない人は追加する）で `threadedComment` の `mentions` に書く。本文を書き換えるとまだ本文にある人のメンションの id を残す。
* **書式:** 次の書式はブックに保持し、保存する。セルの挿入・削除、コピー・切り取り、並べ替えで、セルと一緒に動く。`Font`（`Name` / `Size` / `Bold` / `Italic` / `Underline` / `Strikethrough` / `Color` / `ColorIndex` / `Superscript` / `Subscript`）、`Interior`（`Color` / `ColorIndex` / `Pattern` / `PatternColor`）、`Borders`（`LineStyle` / `Weight` / `Color` / `ColorIndex`。`Borders(xlEdgeBottom)` などの各辺と、辺を指定しない `Borders`、`BorderAround`）、`HorizontalAlignment` / `VerticalAlignment` / `WrapText` / `ShrinkToFit` / `IndentLevel` / `Orientation`、`Locked` / `FormulaHidden`、`ColumnWidth` / `RowHeight`、`Hidden`（行全体・列全体）、`Merge` / `UnMerge` / `MergeCells` / `MergeArea`、表示形式 `NumberFormat`、シート見出しの色（`Tab.Color`）。セルによって値の違う範囲から読むと、VBA の `Null` にあたる `null` を返す。行全体・列全体に設定した書式は、その行・列に後から書き込んだセルにも付く。画面が無いので**描画はしない**。`AutoFit`（行全体・列全体か `Rows` / `Columns` の範囲。ほかのセルの範囲はエラー 1004）は、フォントの名前と大きさから文字の幅と行の高さを見積もって、列の幅・行の高さを変える（`ras book edit` の `fit` の `range` と同じ。Excel 2021 と比べて、行の高さは同じ、列の幅は 1 文字ほどの差）。これ以外の書式のプロパティ（`ThemeColor`、`TintAndShade`、`Style` など）は、どの値でも受け付け、同じ範囲から読むと設定した値を返すが、保存しない。
  * `Range.DisplayFormat`（読み取りだけ）は、ブックの条件付き書式が与える書式を、セルの書式に重ねたもの: `Font`（`Color`・`Bold`・`Italic`・`Strikethrough`・`Underline`）、`Interior`（`Color`・`Pattern`）、`NumberFormat`。カラー スケールの色も `Interior.Color` になる。ほかのプロパティはセルの書式と同じ。条件付き書式は、ブックにあるものと、プログラムが `FormatConditions.Add` で足したもの（下の「テーブル・入力規則・条件付き書式」）。
* **フィル・置換・文字の書式:** Excel 2021 で同じ操作をして、値と `Change` イベントを突き合わせている。
  * `Range.AutoFill(Destination, Type)`: `Destination` は元の範囲を含み、上下か左右の一方へ延ばした範囲（ほかはエラー 1004）。`xlFillDefault`（既定）はフィル ハンドルと同じく、2 つ以上の数値・日付・番号の付いた文字列（`第1回`）を連続データにし、ほかはコピーする（数値 1 つはコピー）。`xlFillCopy` はコピー、`xlFillSeries` は数値 1 つも 1 ずつ増やす。ほかの種類は無い。`Change` は延ばした部分のセルで起きる。`ras book edit` の `autofill` と同じ実装。
  * `FillUp` / `FillLeft`: 最後の行（列）をほかのセルにコピーする。`Change` は範囲全体で起きる（Excel と同じ）。
  * `Range.Replace(What, Replacement, LookAt, , MatchCase)`: セルの数式（数式の無いセルは値）の中の `What` を置き換える。Excel のワイルドカード（`*`・`?`・`~`）、`xlWhole`（セル全体が一致するときだけ）、`MatchCase`（既定は大文字・小文字を区別しない）。セル 1 つの範囲でもそのセルだけ（Excel と同じ）。置き換えたセルごとに `Change` が起きる。書式の置換（`SearchFormat` / `ReplaceFormat`）は無い。
  * `Range.Characters(Start, Length)`: セルの文字列の `Start` から `Length` 文字（省略すると最後まで）。`Text`（代入はその文字を置き換え、新しい文字は置き換えた最初の文字の書式）・`Caption`・`Count`・`Insert`（`Text` への代入と同じ）・`Delete`・`Font`（`Name`・`Size`・`Bold`・`Italic`・`Underline`・`Strikethrough`・`Color`・`Superscript`・`Subscript`。読むと文字によって違えば `Null`）。書式はブックに保存する（`ras book edit` の `set` の `runs` と同じ）。数値・数式のセルの `Text` は Excel と同じくエラー 1004。
  * ふりがな: `Range.Phonetics`（`Count`・`Item`・`Add(Start, Length, Text)`・`Delete`、項目の `Start`・`Length`・`Text`・`Delete`）・`Range.Phonetic`（`CharacterType`・`Alignment`・`Text`）・`Characters.PhoneticCharacters`・`Range.SetPhonetic`・`Application.GetPhonetic`。Excel 2021 と同じく、読みはセルの文字の種類（`CharacterType`）で持ち、種類を変えると読みも変わる。`Add` は文字が無い・文字列を越える・読みが空・ほかの読みと重なる・文字列でないセルでエラー 1004。`PhoneticCharacters` は読みの範囲とちょうど同じ文字のときだけ読みを返し、代入はその文字に掛かる読みを置き換える。セルに値を書くと、同じ文字列でも読みは消え、文字列から文字列なら種類は残る。コピー・すべてと値の貼り付け・切り取り・並べ替え・オートフィルでは読みが付いていく。`SetPhonetic` と `GetPhonetic` の読みは、Excel と同じく MS-IME（Windows の `MSIME.Japan` の逆変換）から作る（`SetPhonetic` は漢字を含む語ごとに読みを付け、句の先頭でない語（「大阪市」の「市」）は前の語と続け、送りがなを除く）。MS-IME の無い環境（macOS・Linux・RAS on web）では、`SetPhonetic` は読みを付けず、`GetPhonetic` はかなをカタカナにしただけの文字列を返し、一度だけ警告する。`Phonetic.Visible`・`Phonetics.Visible` はふりがなを表示するかどうか（「ふりがなの表示」。セルの `ph`）で、代入すると範囲のすべてのセル（空のセルを含む。行・列全体ではセルのある範囲）に設定する。`Phonetic.Font`・`Phonetics.Font` はふりがなのフォント（「ふりがなの設定」のフォント）で、`Name`・`Size`・`Bold`・`Italic`・`Underline`（`xlUnderlineStyleSingle`・`Double`・`SingleAccounting`・`DoubleAccounting`・`None`）・`Color`・`ColorIndex`（`xlColorIndexAutomatic` で自動の色）をブックに保存し、範囲のすべてのセルに設定する（読むのは先頭のセルのもの）。ほかの設定（`ThemeFont` など）は実行中だけ覚えておく。
* **改ページ:** Excel 2021 で同じ操作をして、改ページの位置と種類を突き合わせている。
  * `Worksheet.HPageBreaks` / `VPageBreaks`: 印刷する最初の範囲（印刷範囲、無ければ A1 から使っている最後のセルまで）で、2 ページ目からの各ページが始まる位置。Excel が用紙（サイズ・向き・余白・拡大縮小・ページ数に合わせる設定）から決めるもの（`xlPageBreakAutomatic`）と、手動のもの（`xlPageBreakManual`）。`Count`・`Item`・`For Each`・`Add(Before)`（1 行目・A 列はエラー 1004）、`HPageBreak.Location`（印刷範囲の最初の列のセル。手動のものは A 列）・`Type`・`Extent`・`Delete`（自動のものは何もしない、Excel と同じ）。位置は A4・既定の余白で Excel と同じになることを確かめている。フォントや設定によっては 1 行・1 列ずれることがある。
  * `HPageBreak.Location` / `VPageBreak.Location` にセルを代入すると、改ページをそのセルの行（列）へ動かす（改ページ プレビューで線をドラッグするのと同じ）。動かした改ページは手動になり、元の位置から動かした先までにある手動の改ページは消える。印刷範囲の最初の行（列）へ動かすと、改ページは無くなる。印刷範囲の外はエラー 1004。下（右）へ動かして前のページが用紙に収まらなくなるときは、収まるように `PageSetup.Zoom` が小さくなり（印刷タイトルの行・列も数える）、それより前の自動の改ページは手動になって残る。ページ数に合わせて印刷（`Zoom = False`）のシートでは倍率は変わらない（その向きのページ数を指定しているシートでは動かせない）。`DragOff(Direction, RegionIndex)` は、手動の改ページを解除する。自動の改ページを下・右へ `DragOff` すると、その前のページから印刷範囲の終わりまでが 1 ページに収まる倍率になる（上・左へは何もしない）。
  * `Range.PageBreak`: 行全体（列全体）の上（左）に手動の改ページがあれば `xlPageBreakManual`。ほかの範囲を読むとエラー 1004。代入すると改ページを入れる・外す（セルに代入すると上と左の両方）。`Worksheet.ResetAllPageBreaks` は手動の改ページをすべて外す。手動の改ページはブックに保存する（`ras book edit` の `pageBreak` と同じ）。
* **ブックの保護:** `Workbook.Protect(Password, Structure, Windows)` は、ブックのシート構成を保護する（`Structure` を省略すると `True`。`False` なら何もしない。`Windows` は Excel 2013 以降と同じく無視し、`ProtectWindows` は常に `False`）。`Unprotect(Password)` は保護を解除する。パスワードを付けて保護したブックは、違うパスワード（省略も含む）ではエラー 1004（「入力したパスワードが間違っています。…」）。パスワードなしで保護したブックは、どのパスワードでも解除できる。保護していないブックの `Unprotect` は何もしない。保護しているブックへの `Protect` は、Excel と同じく保護を解除する（パスワードを照合する）。`ProtectStructure` が `True` の間は、`Worksheets.Add`、`Worksheet.Delete` / `Move` / `Copy`（同じブックの中へ）/ `Name` の代入 / `Visible` の代入 / `Tab.Color` の代入がエラー 1004（「ブックは保護されています。変更できません。」）になる。セルの編集・行と列の挿入と削除・名前の定義・シートの保護・別のブックへのコピーはできる。保護はブックに保存する（`workbookProtection`。パスワードは Excel と同じ SHA-512 のハッシュ）。Excel 2021 で同じ操作をして、状態とエラーを突き合わせている。`Worksheet.Protect` / `Unprotect` は何もしない（`ProtectContents` は常に `False`）。
* **ページ設定:** `Worksheet.PageSetup`。次の設定はブックのものを読み書きし、保存する（`ras book edit` の `pageSetup` と同じ内容）。Excel 2021 で同じ操作をして、値とエラーを突き合わせている。印刷（`PrintOut`・`PrintPreview`）は無い。
  * `Orientation`（`xlPortrait` / `xlLandscape`）、`PaperSize`（`XlPaperSize`。用紙を書いていないシートは A4 とする）、`Order`（`xlDownThenOver` / `xlOverThenDown`）、`BlackAndWhite`、`CenterHorizontally` / `CenterVertically`、`PrintGridlines`、`PrintHeadings`、`FirstPageNumber`（`xlAutomatic` か 0 以上の番号。負の番号は扱わない）。
  * `Zoom` は 10〜400 の倍率（小数は切り捨て）か、ページ数に合わせる `False`。`FitToPagesWide` / `FitToPagesTall` は 1 以上のページ数（小数は切り捨て）か、自動の `False`。`Zoom` が数値の間も設定でき、`Zoom = False` にしたときに使われる（Excel と同じ）。
  * `LeftMargin` / `RightMargin` / `TopMargin` / `BottomMargin` / `HeaderMargin` / `FooterMargin` はポイント（`Application.CentimetersToPoints` / `InchesToPoints` で換算する）。
  * `LeftHeader` / `CenterHeader` / `RightHeader` / `LeftFooter` / `CenterFooter` / `RightFooter` は、Excel の書式コード（`&P`・`&N`・`&D`・`&T`・`&F`・`&A`・`&"フォント,スタイル"`・`&14` など）を含む文字列をそのまま持つ。左・中央・右を合わせて 255 文字まで。文字列の中の `&L` / `&C` / `&R` は、その位置から別の部分になる（Excel と同じ）。
  * `PrintTitleRows` / `PrintTitleColumns` は、`"$1:$2"` / `"$A:$B"` の形で返す（シートの名前 `_xlnm.Print_Titles`）。行は `"1:2"` かセル範囲（その行）、列は `"A:B"` かセル範囲（その列）を受け付け、`""` で解除する。1 つの番号だけ・ほかのシート・複数の範囲はエラー。タイトル行は、それより後ろから始まるページの行数を減らす（`HPageBreaks` に反映する）。
  * Excel が受け付けない値（範囲外の `Zoom`、`Orientation = 3`、`Zoom = True` など）は、Excel と同じ実行時エラー 1004（「PageSetup クラスの … プロパティを設定できません。」）。
  * `Draft`（簡易印刷）、`PrintComments`（`xlPrintNoComments` / `xlPrintSheetEnd` / `xlPrintInPlace`。ほかの値は 1004）と `PrintNotes`（`True` で `xlPrintSheetEnd`、`False` で `xlPrintNoComments`）、`PrintErrors`（`xlPrintErrorsDisplayed` / `Blank` / `Dash` / `NA`。ほかの値は実行時エラー 5）、`DifferentFirstPageHeaderFooter` / `OddAndEvenPagesHeaderFooter` / `ScaleWithDocHeaderFooter` / `AlignMarginsHeaderFooter`。
  * `FirstPage` / `EvenPage` の `LeftHeader` などの `Text`: 先頭ページ・偶数ページのヘッダーとフッター（`DifferentFirstPageHeaderFooter` などが `False` の間も設定でき、残る）。1 つの部分が長すぎると 1004、ほかの部分と合わせて 255 文字を超えるとエラー 7（Excel 2021 と同じ）。`OddPage` の部分の `Text` は、Excel 2021 と同じくエラー 438。
  * ヘッダー・フッターの画像: `LeftHeaderPicture` などと `FirstPage.CenterHeader.Picture` などの `Graphic`。`Filename` に画像のファイルを代入すると入れ（無いファイルは 1004、`""` で外す）、`Height` / `Width`（ポイント。縦横比を保つ）を返し・変える。画像はその部分の文字列の `&G` の位置に印刷される（`Filename` は `&G` を足さない。Excel と同じ）。画像を入れる前の `Filename` は 1004、開いたブックの画像の `Filename` は拡張子の無いファイルの名前。
  * `Worksheet.Copy` は、印刷範囲と印刷タイトルを含めてページ設定をコピーする（上の 3 つの項目の設定のうち、プログラムで変えたものはコピーしない）。
* **区切り位置:** `Range.TextToColumns(Destination, DataType, TextQualifier, ConsecutiveDelimiter, Tab, Semicolon, Comma, Space, Other, OtherChar, FieldInfo)`。1 列のセルの文字を、区切り文字（`xlDelimited`）か固定長（`xlFixedWidth`。`FieldInfo` の各組の 1 つ目が列の始まる位置）で切り分け、`Destination`（省略するとその列）から右へ入れる。Excel 2021 で同じ操作をして、セルの数式・値の型・表示形式・エラーを突き合わせている。
  * 切り分けるのはセルに入っているもの（数式のセルは値ではなく数式の文字）で、空のセルは飛ばす。切り分けた文字は、セルに入力したときと同じに読む（`"123"` は数値、`"2026/1/2"` は日付で表示形式が付く、`=` で始まれば数式）。空の文字はそのセルを消す。表示形式が文字列（`@`）のセルは、入力から表示形式が決まるとき（日付・パーセントなど）を除いてそのまま（数値が入る）。
  * `FieldInfo` は `[列の番号, XlColumnDataType]` の組の配列: `xlGeneralFormat`（入力したときと同じ）、`xlTextFormat`（文字列。セルの表示形式も `@` にする）、`xlMDYFormat`〜`xlYDMFormat`（その並びの日付として読む）、`xlSkipColumn`（その列を入れない）。`TextQualifier`（`xlTextQualifierDoubleQuote` / `SingleQuote` / `None`）で囲んだ中の区切り文字は文字として扱い、2 つ続けた引用符は 1 つの引用符になる。
  * 省略した引数は、前に成功した呼び出しのまま（Excel と同じく、アプリケーションが覚えている。最初はタブ区切り・引用符は `"`）。繰り返し呼ぶプログラムは、使わない区切り文字にも `False` を書く。
  * 2 列以上の範囲、切り分けるものの無い範囲はエラー 1004。書き込んだセルについて `Change` / `SheetChange` は起きない（Excel と同じ）。上書きの確認（`DisplayAlerts`）は出さずに上書きする。
* **グラフ:** シートの上のグラフ（`ChartObjects`、`Shapes` の中のグラフ）。扱えるのは `ras book edit` の `chart` が作る 25 種類（集合・積み上げ・100% 積み上げの縦棒と横棒、折れ線（マーカー付き・積み上げ）、円、ドーナツ、面、散布図（マーカー・直線・平滑線）、レーダー）で、ブックのほかの種類のグラフ（3-D・株価・バブル・複合グラフなど）は `Shapes` に図形として現れ、`Chart` のメンバーを使うとエラー 445 になる。Excel 2021 で同じ操作をして、種類・系列・タイトル・凡例・エラーを突き合わせている。
  * `Worksheet.ChartObjects`（`Count`・`Item(名前 | 番号)`・`For Each`・`Add(Left, Top, Width, Height)`・`Delete`）と `ChartObject`（`Name`・`Chart`・`Left` / `Top` / `Width` / `Height`・`TopLeftCell` / `BottomRightCell`・`Index`・`Visible`・`Placement`・`Delete`）。`Add` は系列の無い集合縦棒（タイトルなし、凡例は右）。無い名前はエラー -2147024809、範囲外の番号はエラー 1004（Excel と同じ）。
  * `Shapes.AddChart2(Style, XlChartType, Left, Top, Width, Height)` / `AddChart`: シートで選択しているセル（1 つならその周りのデータ）のグラフを作る（挿入 > グラフと同じ。タイトルあり、凡例は下、レーダーは上）。セルが空なら系列も凡例も無い。位置を省くと 360 × 216 ポイント（Excel はウィンドウの中央に置く）。`Shape.HasChart`・`Shape.Chart`（グラフでない図形ではエラー -2147024809）。
  * `Chart`: `ChartType`（上の 25 種類の `XlChartType`。ほかは実行時エラー）、`SetSourceData(Source, PlotBy)`（先頭行に文字があれば系列の名前、先頭列に文字か日付があれば項目名、左上のセルが空なら両方。`PlotBy` を省くと、データが横長なら行、系列のあるグラフは今の向き。散布図で項目の列が無ければ、最初の列を X にする）、`PlotBy`、`HasTitle`・`ChartTitle.Text` / `Caption`（文字を与えていないタイトルは、系列が 1 つならその名前、ほかは「グラフ タイトル」。タイトルの無いグラフの `ChartTitle` はエラー -2147024809）、`HasLegend`・`Legend.Position`（凡例の無いグラフの `Legend` はエラー 1004）、`SeriesCollection`（`Count`・`Item(番号 | 名前)`・`For Each`）と `Series`（`Name`・`Formula`（`=SERIES(名前,項目,値,番号)`）・`Values` / `XValues`（1 から始まる配列）・`PlotOrder`・`Delete`）。
  * グラフはブックに保存する: プログラムが作った・変えた・削除したグラフは、保存のときに `ras book edit` の `chart`（と `object` の削除）と同じ編集としてファイルに書く。種類や系列を変えたブックのグラフは、色・フォントなどの書式が新しいグラフのものに戻る。ブックのグラフの移動・サイズの変更は、ほかの図形と同じく実行中だけ。
* **アウトライン:** 行と列のグループ化（データ > アウトライン）。Excel 2021 で同じ操作をして、行と列のレベル・非表示・`ShowDetail` を突き合わせている。グループはブックに保存する（`ras book edit` の `group` / `ungroup`・`outline` と同じ実装）。
  * `Range.Group` / `Ungroup`: 行全体・列全体か、`Rows` / `Columns` で取った範囲のレベルを 1 つ深く（浅く）する。それ以外のセル範囲では、Excel と同じく列をグループ化する。レベルは 8 まで（`OutlineLevel` の 8。どの行・列もそれ以上深くできなければエラー 1004）。グループ化されていない範囲の `Ungroup` はエラー 1004。日付・数値の項目のグループ化（引数 `Start`・`End`・`By`・`Periods`）は無い。
  * `Range.OutlineLevel`: 1（グループなし）〜8。レベルが混ざっていれば `Null`、行全体・列全体でない範囲を読み書きするとエラー 1004。
  * `Range.ShowDetail`: 行（列）1 つの、まとめている詳細が表示されているか。`False` を代入すると折りたたみ、`True` で展開する。集計行（集計列）でなくグループの中の行なら、そのグループの集計行と同じに扱う。グループに関係ない行、すでにその状態の行はエラー 1004（Excel と同じ）。展開しても、内側で折りたたまれていたグループは折りたたまれたまま。行・列を `Hidden` で直接隠して、グループの行がすべて隠れると、集計行は折りたたまれた状態になる。
  * `Worksheet.Outline`: `ShowLevels(RowLevels, ColumnLevels)`（そのレベルまで表示し、深い行・列を隠す。0 か省略でその向きは変えない。両方省略・9 以上はエラー 1004。グループに入っていない行・列の表示は変えない）、`SummaryRow`（`xlSummaryBelow` / `xlSummaryAbove`）・`SummaryColumn`（`xlSummaryOnRight` / `xlSummaryOnLeft`）（集計行・集計列がグループのどちら側にあるか。テーブルのあるシートでは、Excel と同じく代入がエラー 1004）、`AutomaticStyles`（値を覚えるだけ）。
  * `Range.ClearOutline`: 範囲の行と列（セル 1 つならシート全体）のグループを解除する。グループに入っていた行・列は表示される。`AutoOutline`・`Subtotal` は無い。
* **テーブル・入力規則・条件付き書式:** ブックのものを、そのときのブックから読む（`ras_book` の `Book.tables` / `validations` / `conditions`）。入力規則と条件付き書式の追加・変更・削除はブックに保存する。Excel 2021 で同じ操作をして突き合わせている。
  * `Worksheet.ListObjects`（`Count`・`Item(名前 | 番号)`・`For Each`）と `ListObject`（`Name`・`DisplayName`・`Range`・`HeaderRowRange`・`DataBodyRange`（データの行が無ければ `Nothing`）・`TotalsRowRange`・`ShowHeaders`・`ShowTotals`・`ShowAutoFilter`・`TableStyle.Name`・`ListColumns`（`ListColumn` の `Name`・`Index`・`Range`・`DataBodyRange`・`Total`）・`ListRows`（`Count`・`Item(番号)` の `Range`・`Index`））、`Range.ListObject`（範囲の左上のセルのテーブル。無ければ `Nothing`）。読み取りだけで、テーブルの作成と変更（`ListObjects.Add`・`Resize`・`ListRows.Add` など）は無い。
  * `Range.Validation`: 読むのは範囲の左上のセルの入力規則（`Type`・`Operator`・`Formula1` / `Formula2`・`AlertStyle`・`IgnoreBlank`・`InCellDropdown`・`ShowInput` / `ShowError`・`InputTitle` / `InputMessage`・`ErrorTitle` / `ErrorMessage`）。入力規則の無いセルでは Excel と同じくエラー 1004。`Formula1` は Excel と同じく、数値とリストの項目はそのまま（`10`・`甲,乙`）、参照と数式は `=` 付き（`=$B$1:$B$5`）。`Add`（範囲に入力規則のあるセルがあれば、Excel と同じくエラー 1004。先に `Delete` する）・`Modify`・`Delete` とプロパティへの代入は、範囲のすべてのセルに対して行う（ほかのセルの入力規則はそのまま残る）。`Value`・`IMEMode` は無い。
  * `Range.FormatConditions`: 範囲のセルにかかる条件付き書式を、優先順位の順に（`Count`・`Item`・`For Each`）。`FormatCondition` は `Type`（`xlCellValue` など）・`Operator`・`Formula1` / `Formula2`（Excel と同じく常に `=` 付き）・`Text`・`Priority`・`StopIfTrue`・`AppliesTo`・`Interior.Color`・`Font`（`Color`・`Bold`・`Italic`）・`NumberFormat`・`Delete`。`Add` は `xlCellValue` と `xlExpression` の規則を範囲に作り（優先順位は最後）、`Interior.Color` などへの代入で書式を付ける（Excel が書くのと同じ差分の書式で保存する）。`FormatConditions.Delete` は範囲のセルから規則を外す（ほかのセルにはかかったまま）。カラー スケール・データ バー・アイコン セットなどの追加（`AddColorScale` など）は無い。`DisplayFormat` は足した規則も含めて求める。
* **ピボットテーブル:** ブックのピボットテーブルを、そのときのブックから読む（`ras_book` の `Book.pivots`）。作成・変更・更新・削除は spreadsheet-core のピボットテーブルのモデルで行い（`addPivot` / `editPivot` / `refreshPivot` / `deletePivot`。下の `pivot` などの編集と同じ）、Excel（日本語版）と同じ配置・見出し・並び順でセルに書いて、ブックに保存する。ブックを開くとき（プロジェクトのブック・`Workbooks.Open`）、「ファイルを開くときにデータを更新する」（`refreshOnLoad`）のキャッシュを Excel と同じく更新する。
  * `Workbook.PivotCaches()`（`Count`・`Item(番号)`・`Create(xlDatabase, ソース)`。ソースはセル範囲、`"Sheet1!R1C1:R9C3"`、テーブルや名前の定義の名前）と `PivotCache`（`CreatePivotTable(場所, 名前)`・`Refresh`・`SourceData`・`SourceType`・`Index`）、`Worksheet.PivotTables(名前 | 番号)`（引数なしでコレクション。`Count`・`Item`・`Add(PivotCache, 場所, 名前)`・`For Each`）、`Range.PivotTable`（左上のセルのピボットテーブル。無ければ Excel と同じくエラー 1004）、`Workbook.RefreshAll`（すべてのピボットテーブルの更新）。
  * `PivotTable`: `Name`（代入で名前の変更）・`TableRange1` / `TableRange2`（フィルターを含まない / 含む範囲）・`DataBodyRange`・`Location`・`SourceData`（`Sheet1!R1C1:R9C3`）・`PivotFields` / `RowFields` / `ColumnFields` / `PageFields` / `DataFields` / `VisibleFields` / `HiddenFields`（名前か番号でフィールド、引数なしでコレクション）・`AddDataField(フィールド, 名前, 集計方法)`・`AddFields(行, 列, フィルター, AddToTable)`・`ClearTable`・`RefreshTable`・`PivotCache()`・`RowGrand` / `ColumnGrand`・`RowAxisLayout(xlCompactRow | xlOutlineRow | xlTabularRow)`・`TableStyle2`・`ManualUpdate`（値を覚えるだけで、変更はすぐ反映する）。
  * `PivotField`: `Name` / `Caption`（値フィールドは代入で名前の変更）・`SourceName`・`Orientation`（`xlRowField` / `xlColumnField` / `xlPageField` / `xlDataField` / `xlHidden` の代入で置き場所を変える。`xlDataField` は数値だけの列なら合計、ほかは個数で値フィールドを足す。Excel と同じ）・`Position`・`Function`・`NumberFormat`（値フィールド）・`Subtotals`（12 要素の配列。最初の「自動」だけを扱う）・`AutoSort(xlAscending | xlDescending | xlManual)`・`CurrentPage`（フィルターのアイテム。`"(すべて)"` ですべて）・`ClearAllFilters`・`PivotItems` / `VisibleItems` / `HiddenItems`。`PivotItem`: `Name`・`Caption`・`Value`・`Visible`（代入で表示・非表示）・`Position`。
  * ピボットテーブルの範囲を丸ごと含む `Range.Clear` / `ClearContents` はピボットテーブルを削除し、一部だけにかかるものは Excel と同じくエラー 1004。日付のグループ化・集計フィールド（`CalculatedFields`）・スライサー・ピボットグラフ・`ShowPages`・`PivotFilters` は無い（ファイルから読んだグループ化・集計フィールドのあるピボットテーブルは、そのフィールドを動かせない）。
* **イベント:** プロジェクトのブックとそのシートの `@on` のハンドラ（`objects/ThisWorkbook.ras` とシートのファイル。§12.2）を、プログラムの操作に応じて呼び出す。順序は Excel が起こす順序に合わせ、`tools/standin-check` で Excel 2021 の実機と突き合わせている。プロジェクトのブック・そのシート・`Application` を指している `WithEvents` の変数のハンドラ（§12.2.2）も、同じ表に従って呼ぶ。シートの上のコントロールのイベント（§12.2.1）は、プログラムがコントロールの値を変えたとき（下の「コントロール」）と、シートプレビューの実行モードでの操作（§14.10.10）で起こす。
* **コントロール:** シートの ActiveX コントロールとフォームコントロールを、プロジェクトのブックのファイルから読み込み（`ras_book` の `Book.controls`）、プログラムの実行中はその状態を持つ。
  * ActiveX コントロールは、シートのメンバー（`Sheet1.CheckBox1`、`this.TextBox1`）、`OLEObjects(名前 | 番号)`（`.Object` がコントロール）、`Shapes(名前).OLEFormat.Object` で参照できる。`Value`・`Text`・`Caption`・`Enabled`・`Visible`・`LinkedCell`・`ListFillRange`・`GroupName`・`Min`・`Max`・`SmallChange`・`LargeChange`、リスト・コンボ ボックスの `ListIndex`・`ListCount`・`List(i)`・`AddItem`・`RemoveItem`・`Clear` を持つ。値は、リンクするセル（`LinkedCell`）があればそのセルを読み書きする（セルへの書き込みでシートの `Change` は起こさない。Excel と同じ）。リスト・コンボ ボックスの項目は、`ListFillRange` のセルか `AddItem` で加えたもの。`BackColor`・`Locked` などの見た目の設定は、値を覚えるだけ。位置と大きさ（`Left`・`Top`・`Width`・`Height`・`TopLeftCell`・`BottomRightCell`・`Placement`）は、`OLEObject`・`Shape`・コントロール自身のどれからも読み書きでき、下の図形と同じく扱う（描画のコントロールの写し（`mc:AlternateContent`）のアンカーから。写しの無いコントロールはエラー 445）。
  * 値を変えると、Excel と同じくコントロールのイベントを起こす（`Application.EnableEvents` では止まらない）: チェック ボックス・オプション ボタン・トグル ボタンは `Change`・`Click`（オプション ボタンをオンにすると、同じ `GroupName` のほかのオプション ボタンはオフになる）、テキスト ボックスは `Change`、リスト・コンボ ボックスは `Change`（選んでいる項目が変われば `Click` も）、スピン ボタン・スクロール バーは `Change`（`Min`〜`Max` に収める）。同じ値の代入では起こさない。
  * 図形・画像・テキスト ボックス・線・グループ・グラフとコントロールは `Shapes` に、ブックの描画の順（重なりの順）に入る（描画に写しの無いコントロールはその後）。`Name`・`Type`（`msoPicture` など）・`Left`・`Top`・`Width`・`Height`・`TopLeftCell`・`BottomRightCell`・`Placement`・`IncrementLeft`・`IncrementTop`・`Fill.Type`（画像で塗りつぶした図形は `msoFillPicture`）・`OnAction`・`Visible`・`TextFrame.Characters().Text`・`GroupItems`（グループの中の図形）・`Delete` を持つ。
    * **名前:** Excel の VBA と同じく、Excel が付ける名前（ファイルには Excel の言語で入る。「正方形/長方形 1」）は英語で返す（`Rectangle 1`）。Excel の名前は、図形の種類の名前と、シェイプ番号から 1 を引いた数。その図形の種類の名前で、その数のときだけ英語にする（「正方形/長方形 99」・ほかの種類の名前・前の版の Excel の名前（「円/楕円 2」「線吹き出し 2 (枠付き) 117」）はそのまま）。種類ごとの名前は Excel 2021（日本語）で作った表による。`Shapes(名前)`・`GroupItems(名前)` は、英語の名前でもファイルの名前でも引ける。
    * **位置と大きさ:** Excel と同じく、描画のアンカー（2 つのセルとその中のオフセット、1 つのセルと大きさ、シート上の位置と大きさ）を、その時点の列の幅・行の高さに当てはめてポイントで計算する（100% の表示で 1 ピクセルが 0.75 ポイント。列の幅は既定のフォントの数字の幅から Excel と同じくピクセルにする。オフセットはそのセルの大きさまでで、非表示の行・列の中の点はその行・列の境界線にある）。グループの中の図形は、グループの枠の中の位置（ファイルの変換）から計算する。`Range` の `Left`・`Top`・`Width`・`Height` も同じ計算による。
    * **セルとの関係（`Placement`）:** アンカーの `editAs` による。`xlMoveAndSize`（`twoCell`）の図形は 2 つのセルのマーカーで持ち、行の高さ・列の幅・表示を変えると一緒に動いて伸び縮みする。`xlMove`（`oneCell`。`oneCellAnchor` も）は左上のマーカーと大きさで持ち、動くが大きさは変わらない。`xlFreeFloating`（`absolute`）はシート上の位置で持ち、動かない。`Placement` を代入すると、今の位置のまま持ち方を変える。
    * **セルの挿入・削除:** Excel と同じく、マーカーを動かす。挿入した行（列）以降にあるマーカーはその数だけ後ろへ、削除した行（列）の後ろのマーカーは前へ、削除した行（列）の中のマーカーは削除した最初の行（列）の先頭（オフセット 0）へ。行全体・列全体でないセルの挿入・削除では、左上のマーカーがその範囲の列（行）にある図形だけが動き、移った先のセルより大きいオフセットはセルの終わり（1/3 ピクセル手前）までになる。`xlMove` の図形は左上のマーカーだけが動き、`xlFreeFloating` の図形は動かない。
    * `TopLeftCell`・`BottomRightCell` は、アンカーの最初・最後のマーカーのセル（Excel と同じく、図形がセルの境界線で終わるときは次のセル）。最後のマーカーの無いもの（`xlMove` の右下・`xlFreeFloating`）とグループの中の図形は、角の点にあるセル。
    * `Left` などへの代入（移動・大きさの変更）は、その位置を `Placement` に従ってアンカーにし直す（その後の行の高さの変更や挿入・削除で、Excel と同じく動く）。位置・名前・表示・マクロの変更は、下の「保存」のとおりブックに保存する。
    * **追加:** `Shapes.AddShape`（`msoAutoShapeType` の 1〜111）・`AddTextbox`・`AddLine`・`AddPicture`（幅・高さの -1 は、画像の解像度による大きさ）・`AddFormControl`（エディット ボックスは Excel と同じくエラー 1004）と `OLEObjects.Add`（Microsoft Forms 2.0 のコントロールの ProgID）。Excel 2021 と同じく番号と名前を付けて置く: 描画の図形は、実行中にそのシートで使われていない最小の番号（2 から。削除した図形の番号は使い直さない）で、名前は種類の英語の名前と番号から 1 を引いた数（`AddPicture` は番号そのもの）。コントロールはメモと同じ VML の番号（1025 から）で、フォームコントロールの名前は 1024 ずつの区切りの中の番号（`Button 5`）、文字は Excel の言語の名前（`ボタン 5`）。ActiveX は種類ごとに空いている最小の番号（`CommandButton2`）で、キャプションも同じ。フォームコントロールと ActiveX の位置と大きさは Excel と同じくピクセルに揃える。`Placement` は Excel と同じく種類による（図形・ボタン・ラベル・スピンは `xlMoveAndSize`、画像・ほかのフォームコントロール・ActiveX は `xlMove`）。足したものは `Shapes` のほかの図形とコントロールの後（メモの枠の前）に入る。`Delete` で図形もコントロールも（`OLEObject.Delete` も）消せる。
    * `Rotation`（0 以上 360 未満にする）・`IncrementRotation`・`ZOrder`（`msoBringToFront` / `msoSendToBack` / `msoBringForward` / `msoSendBackward`。図形・グラフ・フォームコントロール・ActiveX は 1 つの重なり順）・`ZOrderPosition`（`Shapes` の中の順）・`AutoShapeType`（読み取り）、`TextFrame.Characters().Text` と `TextFrame2.TextRange.Text` への代入。コントロールの `Rotation` は 0 で、代入は Excel 2021 と同じくエラー -2147024809（図形はロックされているため、回転できません）、`IncrementRotation` は何もしない。
    * **保存:** プログラムが足した・消した・変えた図形とコントロール（位置と大きさ・名前・`Visible`・`OnAction`・回転・文字・`Placement`・文字のはみ出しと `AutoSize`・重なり順、フォームコントロールのリンクするセル・項目の範囲・値・`Min` などの設定）は、グラフと同じく、保存のときに `ras book edit` の編集（`shape`・`picture`・`control`・`activeX`・`object`）としてファイルに書く。Excel 2021 で同じ操作をして保存したファイルに合わせている: フォームコントロールは Excel 2010 以降の形（`<controls>`・`ctrlProps`・描画の写し・VML）で書き、VML だけで書かれたシートのコントロールもそのとき同じ形に書き直す（Excel は保存のたびにそうする）。重なり順は描画のアンカーの順（コントロールの写しも入る。VML の順は変えない）。回転は `a:xfrm` の `rot` で、45° 以上 135° 未満と 225° 以上 315° 未満ではアンカーが縦横を入れ替えた枠になる。コントロールの位置は Excel と同じくピクセルに揃えて書く（実行中は代入した値のまま）。非表示は図形が `cNvPr` の `hidden`、コントロールが VML の `visibility:hidden`。マクロは代入したとおりに書く（`Module1.go`）。グループの中の図形（`GroupItems`）の変更（位置と大きさ・名前・`Visible`・`OnAction`・回転・文字・削除）は、その図形の番号の `object` 編集でグループの中に書く（Excel と同じく、グループの外に出ればグループを広げる。最後の図形を消せばグループも消える）。ActiveX コントロールのキャプション（`Caption`）と、リンクするセルの無いものの値（チェック ボックス・オプション ボタン・トグル ボタンのオン／オフ、テキスト・リスト・コンボ ボックスの値、スピン ボタン・スクロール バーの値）は、`object` 編集の `text`・`checked`・`value` としてコントロールのデータに書く。ファイルのコントロール（VML のシェイプ・描画の写し）は互換レイヤーのブック（spreadsheet-core）が読んだまま保存する。
    * **実行中の表示:** シートプレビューの実行モードと RAS on web は、ファイルに上の編集をしたものから図形とコントロールを描く（足した図形・画像・線・テキスト ボックスとコントロール、削除、移動、回転、重なり順、非表示がそのとき見える）。
  * フォームコントロールは `Shapes(名前)`（`Name`・`Visible`・`OnAction`・`FormControlType`・`ControlFormat`、図形と同じ位置と大きさ）で参照できる。`ControlFormat` は `Value`（チェック ボックス・オプション ボタンは `xlOn` / `xlOff` / `xlMixed`、リスト・ドロップダウンは選んでいる項目の番号、スピン・スクロールは値）・`LinkedCell`・`ListFillRange`・`ListIndex`・`ListCount`・`List`・`AddItem`・`RemoveItem`・`RemoveAllItems`・`Min`・`Max`・`SmallChange`・`LargeChange`・`Enabled` を持つ。シートのオプション ボタンは 1 つのグループとして扱い、リンクするセルには選んでいるボタンの番号を書く。フォームコントロールの値の変更ではマクロを実行しない（Excel と同じ）。
  * `ras test` では、テストごとにコントロールの状態もブックのファイルのとおりに戻す（図形・コントロールの位置とメモの枠は、テストの中で変わっていればブックのファイルのとおりに戻す）。

  | プログラムの操作 | イベント（シート、続いてブック） |
  |---|---|
  | セルの値・数式の書き込み、`Clear` / `ClearContents`、貼り付け・切り取り、セルの挿入・削除、並べ替え、`RemoveDuplicates`、`FillDown` / `FillRight` | `Change` / `SheetChange`（`target` は変更された範囲） |
  | 上の操作やフィルター、行の非表示、`Calculate` で、数式が計算し直された | そのシートの `Calculate` / `SheetCalculate`（`Change` より先） |
  | `Range.Select`、`Application.Goto` | `SelectionChange` / `SheetSelectionChange` |
  | `Worksheet.Activate` / `Select`（アクティブなシートが変わるとき） | 前のシートの `Deactivate` / `SheetDeactivate`、次のシートの `Activate` / `SheetActivate` |
  | `Worksheets.Add` | `NewSheet`、続いて上のシートの切り替え（`Worksheet.Copy` は、Excel と同じく `NewSheet` を起こさない） |
  | `Worksheet.Delete` | そのシートの `BeforeDelete` |
  | `Workbook.Save` / `SaveAs` | `BeforeSave`（`cancel` を `true` にすると保存しない）、`AfterSave` |
  | `Workbook.Close` | `BeforeClose`（`cancel` を `true` にすると閉じない） |
  | `Hyperlink.Follow` | リンク先の選択による `SelectionChange` などの後に、`FollowHyperlink` / `SheetFollowHyperlink`（`target` はその `Hyperlink`） |
  | ほかのブックとの間の `Workbook.Activate` | `Deactivate` / `Activate` |

  * `Application.EnableEvents` が `False` の間（`fastMode()` / `suspendEvents()` の間を含む）は起こさない。ハンドラの再入防止（§12.2）は VBA ビルドと同じで、ハンドラの中の書き込みがそのハンドラ自身を呼び直すことはない（`reentrant: true` を除く）。
  * ハンドラで捕捉されなかったエラーは、VBA ビルドの RAS エラーダイアログ（`RAS_EventError`）と同じく実行を止めない。エラーの内容と RAS の位置をデバッグ コンソールに表示して、元の文の続きを実行する。エラーで止めたい場合は、VS Code のブレークポイントの「捕捉された例外」を有効にする。
  * `Calculate` は、数式を書き込んだシートと、書き換えたセルに依存する数式のあるシートで起こす（`NOW` などの揮発性関数だけのシートでは起こさない）。`Calculate` / `SheetCalculate` のハンドラがあるときは、セルを書き換えるたびにその場で計算する。
  * `Hyperlink.Follow` で `FollowHyperlink` を起こすこと（Excel の説明はリンクをクリックしたときのもので、リンク先へ移動した後に起こるとされる）は、Excel の実機と突き合わせていない（`tools/standin-check` の `events.links`）。
  * `Workbook.Open`、ユーザーの操作で起きるイベント（`BeforeDoubleClick` / `BeforeRightClick`、クリックによる `FollowHyperlink`）、ウィンドウのイベント、`Workbooks.Open` で開いたほかのブックのイベントは起こさない。
* **文字列の変換・書式（VBA の関数）:** 日本語版の Excel と同じ結果にする（Excel 2021 と突き合わせた）。
  * `StrConv`: 変換（0 以外の変換の指定）では、Excel と同じくシステムのコード ページ（932、Shift_JIS）を通す。932 に無い文字（波ダッシュ「〜」U+301C、`€`、U+2212 など）は「?」（`vbWide` では「？」）、記号の付いたラテン文字は記号を除いた文字（`é` → `e`）になる。`vbProperCase` は、ほかの変換の後に単語の頭を大文字にする。
  * `Format` の日付の書式（`yyyy`・`yy`・`m`・`mm`・`d`・`dd`・`h`・`hh`・`n`・`nn`・`s`・`ss` と、`/`・`:`・`_`・空白・`年` などの文字、`"…"`・`\` の文字）は RAS が書式にする。VBA と同じく、時（`h`・`hh`）の直後の `m`・`mm` は分（`hh:mm`）、ほかは月（`mm:ss` は月）。それ以外の書式（`ddd`・`AM/PM` など）は `WorksheetFunction.Text` で書式にする（`TEXT` は `n` を分として読まない）。
* **ファイルと正規表現:** `Scripting.FileSystemObject`・`Scripting.Dictionary`・`VBScript.RegExp`・`ADODB.Stream` は、ランタイムの JavaScript 実装を使う（§14.10.5）。ほかの COM オブジェクトは作れない（エラー 429）。
* **マクロの呼び出し（`Application.Run`）:** プロジェクトの関数（`Module.proc`、1 つに決まれば `proc`、前にプロジェクトのブックの `'Book.xlsm'!`）は、引数を値で渡して呼ぶ。プロジェクトのモジュールにその名前の関数が無ければ、Excel と同じエラー 1004（「マクロ '…' を実行できません。…」）。ほかの名前は手書き VBA とみなす（下の「Excel が必要なもの」）。
* **`Application.OnTime`:** 予約したマクロ（`Run` と同じ名前の書き方）を、その時刻が来た後、プログラムが手の空いたときに呼ぶ。Excel 2021 で測ったとおりにする。
  * 呼ぶのは `DoEvents`（`sleep` / `waitUntil` / `yieldNow` を含む）の中と、実行した関数が終わった後（`ras run` とデバッグ実行は、予約が無くなるまでその時刻を待って呼んでから終わる）。シートプレビューの実行モードでは、ユーザーの操作の合間に、その時刻が来たら呼び、変わったところをプレビューに描き直す（プレイグラウンドのブックのタブでは、次の操作のときに描き直す）。`Application.Wait` の間は呼ばない。テストでは、テストの終わりに残っている予約は捨てる。
  * 時刻の来たものは時刻の順に呼び、同じ時刻のものは後に予約したものから呼ぶ。`LatestTime` を過ぎていたものは呼ばない。
  * `Schedule:=False` は、同じ時刻・同じ名前の予約をすべて取り消す。無ければエラー 1004。
  * 呼んだマクロのエラーは、イベント ハンドラーのエラーと同じに扱う（`ras run` の報告、テストの `[test] event-errors`）。
* **別の Excel（`CreateObject("Excel.Application")`）:** 別の Node のプロセスで同じプログラムを動かし、その Excel にする。COM の別の Excel と同じく、ブック・モジュールの変数・`OnTime` の予約は別々で、呼び出しはその Excel が手の空くまで（実行中のマクロが終わるまで）待つ。
  * 起動したときは Excel と同じく、表示しない（`Visible` が `False`、`UserControl` が `False`）・ブックが無い（`Workbooks.Count` が 0）。
  * `Workbooks.Open` でプロジェクトのブックを開くと、そのブックでプログラムが動く（読み取り専用で開けば `ReadOnly` が `True`。`@on("Workbook.Open")` のハンドラを呼ぶ）。`Run` でプロジェクトの関数を呼べ、`OnTime` の予約は、手の空いたときに呼ぶ。
  * `Quit` すると、その Excel のプロセスは終わり、その後の呼び出しは Excel と同じエラー -2147417848（「起動されたオブジェクトはクライアントから切断されました」）。プロセスが落ちたときは -2147023174（「RPC サーバーを利用できません」）。`Quit` しなかった Excel は、起動したプログラムが終わるときに終わらせ、その旨を表示する。
  * その Excel のユーザーフォーム（`dialog` モジュールのダイアログも）は、起動したプログラムのフォームを表示するところ（VS Code のデバッグ実行のパネル）に表示し、モーダルのものにもそこで応答する（Excel でも、表示しない Excel のフォームは画面に出る）。フォームを表示できない実行（`ras run`・`ras test`）では、モードレスで表示したもの（進み具合のダイアログなど）はそのまま動き、モーダルで表示したものはエラー 429。`answerDialog` の応答は、その Excel のプログラムで与える（`Run` でその Excel の関数から `answerDialog` を呼ぶ。モジュールの変数は Excel ごとのため）。
  * その Excel の `MsgBox`・`InputBox`・`GetOpenFilename`・`GetSaveAsFilename` は、起動したプログラムのものと同じく応答する（`ras run` の `--msgbox` などの応答・実行の報告、テストの `mockMsgBox` など）。`debug.print` の出力は表示しない（Excel でもその Excel のイミディエイト ウィンドウに出る）。エラーの表示は標準エラー出力に出る。
  * この Excel のオブジェクト（`Worksheet`・`Range`・クラスのインスタンス・`Dictionary` など）は、別の Excel に渡せる（`xl.Run("Module.proc", ws)` など）。渡した先で呼ぶと、この Excel で動く（この Excel が手の空いているとき: 別の Excel の呼び出しを待つ間、`DoEvents`、実行した関数が終わった後）。渡したものが戻ってくると元のオブジェクトになる（`Is` が `True`）。Excel 2021 と同じく、渡した `Worksheet` の `Application` は別の Excel の `Application` ではない。構造体（`Type`）は渡せない（エラー 13）。
  * やり取りは一時フォルダーのファイルで行う（1 回の呼び出しに数ミリ秒かかる）。
* **`GetObject`:** Excel 2021 で測ったとおりにする。
  * `GetObject(, "Excel.Application")`（RAS では `getObject(className: "Excel.Application")`）は、動いている Excel、つまりプログラムを動かしている Excel の `Application`。`CreateObject("Excel.Application")` で起動した Excel の中では、起動したほうの Excel（Excel でも、最初に起動した Excel が返る）。ほかのクラスはエラー 429。
  * `GetObject("", class)` は `CreateObject(class)` と同じ（`Excel.Application` なら新しい Excel）。`GetObject()` はエラー 13、`GetObject("")` はエラー 5。
  * `GetObject(file)` は、そのファイルを開いているブック（この Excel、別の Excel の順に探す）。どこにも開いていなければ、この Excel で開いて返す: ウィンドウは表示しない（`Windows(1).Visible` が `False`）、アクティブなブックは変わらない。ブックのファイル（`.xlsx`・`.xlsm`・`.xltx`・`.xltm`）でないもの・無いファイル・フォルダーはエラー 432。クラスを付けるなら `Excel.` で始まるもの（`Excel.Sheet` など）。
* **シートのコピーと移動（`Worksheet.Copy` / `Move`、`Sheets(Array(...)).Copy` / `Move`）:** Excel 2021 で測ったとおりにする。
  * `Sheets(Array("A", "B"))`（`Worksheets(...)` も）は、配列で名前・番号を指定したシートの組（`Count`・`Item`・`For Each` は配列の順。無いシートはエラー 9）。`Copy` / `Move` は、配列の順ではなくブックの順に、まとめて指定した位置に入れる。同じブックの中のコピーでは、コピーどうしの参照はコピーを参照する（`'B (2)'!A1`）。最初のコピーがアクティブになる。`Delete` は 1 枚ずつ削除し、すべてのシートを指定するとエラー 1004。`Select` は最初のシートをアクティブにする（互換レイヤーには複数のシートの選択が無い）。`Worksheets` そのものの `Copy` / `Move` は、すべてのシート。
  * 同じブックの中でコピーしたシートは、元のシートのモジュールのコードを持つ（Excel と同じ）。コピーのイベント（`Activate`・`Change` など）でそのハンドラを呼び、`this` はコピー、モジュールの変数はコピーのもの（コピーした時点の元のシートの値から始まる）になる。別のブックへコピー・移動したシートのイベントは起こさない（RAS が生成するシートのモジュールはプロジェクトのほかのモジュールを呼ぶため、Excel でもそのブックではコンパイル エラーになり、イベントは動かない）。
  * 移動先・コピー先を省くと新しいブックを作り、そのシートだけを入れる（ブックの名前は `Workbooks.Add` と同じく `Book1`・`Book2`…、テーマは元のブックのもの）。ほかのブックのシートを指定すると、その前・後に入れる。そのブックに同じ名前のシートがあれば、`Sheet1 (2)`・`Sheet1 (3)`… にする。コード名は、そのブックで空いている最初の `Sheet<n>`。
  * そのブックがアクティブになり、コピー（移動したシート）がそのアクティブなシートになる。`NewSheet` は起こさない（Excel と同じ）。移動では、元のシートのオブジェクトが移動先のブックのそのシートになる。ブックのただ 1 枚のシートを移動すると、Excel と同じく元のブックは閉じる（プロジェクトのブックのときはエラー 445）。表示されているシートが無くなる移動は、Excel と同じエラー 1004。
  * シートの数式・名前・グラフのうち、そのシート自身への参照はコピーへの参照になる。シートの範囲の名前はコピーのものになり、ブックの範囲の名前のうち、そのシートを参照するものと、ブックのどこかの数式が使うものも付いてくる。そのブックに同じ定義の名前があれば足さず、違う定義の名前があれば、コピーのシートの範囲の名前にする。
  * そのブックに同じ名前のテーブルがあれば、テーブルを `<名前>_2` などに改名し、コピーの数式もそれに合わせる（Excel は `<名前>3` のように、ブックのテーブルの番号を付ける）。ほかのシートを参照する入力規則・条件付き書式は、Excel と同じくコピーしない。
  * シートの数式やシートが使う名前が元のブックのほかのシートを参照しているときは、Excel と同じく元のブックへの外部参照（`[src.xlsx]Sheet2!A1`。ファイルでは `[1]Sheet2!A1` とリンクのパート）になる。移動では、残ったシートの数式と名前のうち、移動したシートを参照するものが、移動先のブックへの外部参照になる。数式はその時点の値を保ち、リンクのパートには参照するセルの値を書く（保存したことの無いブックへのリンクはその名前（`[Book2]`）で、そのブックを `SaveAs` するとリンクもそのファイルに変わる）。数式の表示は Excel と同じく、リンク先のブックを開いている間はファイル名（`[src.xlsx]C!A1`）、閉じていればフルパス。Excel は両方のブックを開いている間リンク先の値の変更に追従するが、互換レイヤーは追従しない（`UpdateLink` で読み直す）。ほかのシートのテーブルを参照するもの、シートをまたぐ参照（`Sheet1:Sheet3!A1`）、移動で残る配列数式が移動したシートを参照するもの、ほかのブックへのリンクを使う数式のあるシートは、Excel が必要である旨のエラー 445 になる。ほかのシートを参照するブックの名前でシートが使わないものは、付いてこない。
* **Excel が必要なもの:** 手書き VBA（`Application.Run`）、ほかのアプリケーションとのクリップボードの受け渡し、テーブルやシートをまたぐ参照が外部参照になる別のブック・新しいブックへのシートのコピーと移動（上記）、ダイアログ（`GetOpenFilename` など）は、Excel が必要である旨のエラー 445 になる。未実装のメンバーはエラー 438。
* **保存:** プロジェクトのブックと `Workbooks.Open` で開いたファイルは上書きしない。プログラムが変更したブックは、終了時（および `Save` / 開いたファイルへの `SaveAs` のとき）に `build/debug/workbooks/<ブック名>` に保存し、デバッグ コンソールに表示する。保存は spreadsheet-core で行う。VBA プロジェクト（その署名も）・ActiveX コントロール・フォームコントロール・グラフ・SmartArt・ピボットテーブル・スライサーなどは残るが、spreadsheet-core が持たないもの（フォームコントロールの VML。spreadsheet-core の README の「まだ足りないもの」）は落ちる。マクロの無いブックは `.xlsx` で保存する。
* **入力:** `InputBox` は既定値を返し（既定値が無ければキャンセル）、その旨をデバッグ コンソールに表示する。`MsgBox` は COM の無いときと同じく、デバッグ コンソールに表示して `vbOK` を返す。

#### 14.10.9 一時停止（`debugger` 文）

`debugger;` は、デバッガが接続していればその位置で実行を一時停止する文（TypeScript / JavaScript と同じ）。ブレークポイントを置けない・置きにくいところ（プレイグラウンドで実行を始めた直後、モジュールの初期化、テスト）で止めるために使う。

```typescript
export function rebuild() {
    for (let r = 2; r <= last; r++) {
        if (ws.cells(r, 1).value == "") debugger;   // 空のセルの行でだけ止める
        total += ws.cells(r, 2).value;
    }
}
```

* **構文:** `debugger` はキーワードで、識別子には使えない（メンバー名 `x.debugger` は使える）。文としてのみ書け、末尾の `;` は他の文と同じく省略できる。モジュールのトップレベルに書いたものは、他のトップレベルの文と同じく `Main`（§12.4）の文になる。
* **デバッグ実行（`ras build --target js`）:** JavaScript の `debugger;` をそのまま出力する（ソースマップの対応付けも他の文と同じ）。VS Code のデバッグ実行（js-debug）・プレイグラウンドの開発者ツール（§14.10.10）では、その行で一時停止する。デバッガが接続していない実行（`ras run`、`ras test`、開発者ツールを開いていないプレイグラウンド）では何もしない。
* **エントリポイントでの一時停止:** デバッグ実行で始められる関数（§14.10）には、本体の最初の文の前に `if ($rt.breakOnEntry) { $rt.breakOnEntry = false; debugger; }` を出力する。ソースマップではその最初の文（本体が空なら関数の宣言）の行に対応付けるので、デバッガは `.ras` のその行で止まっているように表示する。`$rt.breakOnEntry` は、ランタイムの `run(entry, { breakOnEntry: true })`（`ras-main.js` には環境変数 `RAS_BREAK_ON_ENTRY=1`）がエントリポイントを呼ぶ間だけ立て、最初に通ったところで下ろすので、止まるのは実行の入口の 1 回だけである（再帰やほかの関数からの呼び出しでは止まらない）。プレイグラウンドのデバッグ実行（§14.10.10）と、VS Code の `launch.json` の `stopOnEntry: true` がこれを使う。
* **VBA ビルド:** 何も出力しない（行番号 `Erl` も振らない）。VBA の `Stop` は出力しない。ユーザーの Excel で VBE が開いて止まることがないよう、配布するブックに影響を残さないためである。ループ融合・一括転送（§8〜§9）の適用条件にも影響しない。
* **VBA からの変換（`ras vba2ras`）:** VBA の `Stop` は従来どおり対応しない（変換しない旨のエラー）。

#### 14.10.10 プレイグラウンドでのデバッグ（ブラウザの開発者ツール）

プレイグラウンド（`web/`）は、`ras build --target js` の出力（§14.10.2）を Web Worker の中で動かす。デバッガはブラウザの開発者ツール（Chrome / Edge の DevTools など）をそのまま使い、プレイグラウンド自身はデバッガを持たない（§14.10.1 と同じ方針）。

* **モジュールの読み込み:** ランタイム（`web/src/runtime/node.ts`）は、各モジュールを `//# sourceURL=/project/build/debug/<モジュール>.js` を付けて評価する。ソースマップは、ページの URL を基準に解決すると存在しない場所を指し、ブラウザ内のファイル（メモリ上の `fs`）を開発者ツールは読めないため、モジュールの末尾の `//# sourceMappingURL=<モジュール>.js.map` を取り除き、次のように書き換えたマップを `data:` URL（`application/json`、base64）で付け直す。
  * `sources` を、`fs` の中のパスの `ras://` URL にする（`../../src/main.ras` → `ras://project/src/main.ras`、標準ライブラリは `ras://stdlib/ras_collections.ras`）。ページの URL によらない絶対 URL にするためである。
  * `sourcesContent` に、その時点の `.ras` ファイルの内容を入れる（標準ライブラリは、マップにある本文をそのまま使う）。
  * `mappings` などそのほかは変えない。ランタイムが例外の位置を `.ras` に直すとき（`Error.prepareStackTrace`）は、従来どおり `fs` の `.map` を読む。
* **使い方:** 開発者ツールの「ソース」（Sources）で、実行用のワーカー（`worker.js`）の下の `ras://project/…` に `.ras` のファイルが表示される。行番号をクリックしてブレークポイントを置き、ステップ実行・変数の確認・コンソールでの式の評価ができる。ワーカーは実行のたびに作り直すが、ブレークポイントはファイルの URL で覚えられ、次の実行でもそのまま効く。ただし、ワーカーは実行が終わると消えるため、`.ras` が表示されるのは実行している間だけである。ブレークポイントを置くには、次の「デバッグ実行」で止めるか、`debugger;`（§14.10.9）を書いて実行し、その位置で止める。
* **デバッグ実行:** 実行ボタンの横のメニューの「デバッグ実行（開発者ツール）」は、開発者ツールを開くよう案内するダイアログを出し、OK で選んだ関数を実行する。開発者ツールが開いていれば、その関数の `.ras` の最初の行（モジュールの初期化の後）で一時停止する（エントリポイントでの一時停止。§14.10.9）。止まっている間に `.ras` にブレークポイントを置いて再開（F8）できる。開いていなければ、ふつうの実行と同じになる。エディタでは、実行の入口になる関数（VS Code 拡張の「デバッグ実行」の CodeLens と同じ関数。§14.10）の上の行に「実行」「デバッグ実行」を表示し、押すとその関数を選んで実行・デバッグ実行する（wasm の `compile` の結果の `runTargets`）。デバッグ実行では `ras-main.js` に環境変数 `RAS_BREAK_ON_ENTRY=1` を渡す。
* **一時停止中のページ:** 止まるのはワーカーだけで、ページ（エディタ・ブックの表示）は操作できる。「停止」でワーカーを終了できる。
* **表示されるもの:** ローカル変数名は RAS のまま（§14.10.1）だが、値は JavaScript の値（§14.10.3 の対応）であり、Excel のオブジェクトはExcel 互換レイヤー（§14.10.8）のオブジェクトとして見える。

#### 14.10.10 シートプレビューの実行モード

VS Code 拡張のシートプレビューでプロジェクトのブック（`ras.toml` の `workbook`）を表示しているとき、リボンのタブの右端のスイッチで **編集モード** と **実行モード** を切り替える。編集モードはブックのファイルを編集する（§14.14）。実行モードは Excel の「デザインモード」を外した状態にあたり、シートでの操作がプログラムのイベントを起こす。

* 実行モードにすると、拡張はプロジェクトをビルドし（`ras build --target js`）、Excel 互換レイヤー（§14.10.8）でプログラムを起動する（`node ras-main.js --serve <dir>`）。起動時に `Workbook.Open` を起こす。プログラムはモードを抜けるまで動き続け、モジュールの変数は操作をまたいで残る。
* シートでの操作と、起こすイベント（Excel と同じ順。ブックの `Sheet…` イベントも起こす）:

  | 操作 | イベント |
  |---|---|
  | シートの見出しのクリック | 前のシートの `Deactivate`、選んだシートの `Activate` |
  | セル・行・列の選択（ドラッグは離したとき） | `SelectionChange`（同じ選択では起こさない） |
  | セルへの入力（Enter・Tab・Ctrl+Enter）、Delete での削除 | `Calculate`（数式が計算し直されたシート）、`Change`。入力は `Range.Formula` への代入と同じに扱う |
  | セルのダブルクリック | `BeforeDoubleClick`。ハンドラーが `cancel` を `true` にしなければセルの編集を始める |
  | セルの右クリック | `BeforeRightClick`。取り消されなければメニューを開く |
  | ActiveX コントロールのクリック | `GotFocus`（フォーカスが移ったとき）、`MouseDown`・`MouseUp`（`button` = 1、`shift`、コントロール内の位置をポイントで）、`Click`。フォーカスがほかのコントロール・セルに移ると `LostFocus` |
  | 図形・フォームコントロールのクリック | `@on("<名前>.Click")` のハンドラー。無ければ登録されたマクロ（`OnAction`）の関数 |

* クリックはコントロールの状態も変える（§14.10.8 の「コントロール」。その変更が `Change`・`Click` を起こす）: チェック ボックス・トグル ボタンはオン／オフを切り替え、オプション ボタンはオンにする。スピン ボタンは押した側（上・右で増える。`SpinUp`・`SpinDown` も起こす）、スクロール バーは両端の矢印で `SmallChange`、つまみの前後で `LargeChange` だけ値を変える。リスト ボックスはクリックした項目を選ぶ。テキスト ボックス・コンボ ボックスは下に入力欄（コンボ ボックスは項目の一覧も）を出し、Enter で `Text` に入れる（`Change`）か、選んだ項目にする。フォームコントロールのチェック ボックス・オプション ボタン・リスト・ドロップダウン・スピン・スクロールも同じく値を変えてから、マクロを実行する。無効（`Enabled` が `false`）のコントロールは何もしない。
* コントロール・図形のハンドラーは、JavaScript の出力ではシートのモジュールの `controls` に登録する。
* 操作のたびにプログラムはブックとコントロールの状態（`controls.json`）を書き出し、セル・コントロールの状態・アクティブなシートが変わったときは、シートプレビューをその内容で描き直す（コントロールの値・キャプション・項目・表示／非表示。`ras book view --controls`）。ブックのファイルは変えない（プログラムが変えたブックは、モードを抜けたときに `build/debug/workbooks/` に保存する）。編集モードに戻ると、ブックのファイルの内容を表示する。
* 実行モードで行えるのは、セルへの入力・削除と選択、シートの切り替え、オブジェクトのクリックだけ。書式・挿入・削除・元に戻すなどの編集は、編集モードに切り替えて行う。図形・コントロールはクリックの対象になり、選択・移動はできない。
* `debug.print` の出力は「出力」パネル（RAS Debug）に、`msgBox` は通知に表示する（互換レイヤーは OK で応答する）。ハンドラーが捕まえなかったエラーは通知に表示し、プログラムは続ける。フォームの表示は、デバッグ実行と同じくパネルに表示する。
* プログラムのソースを変えたときは、モードを切り替え直すとビルドし直す。
* プレイグラウンドのブックタブにも同じスイッチがある（プロジェクトのブックを、実行前の表示で）。プログラムは Web Worker の中で同じ `ras-main.js --serve` を動かし（Excel 互換レイヤーは wasm の `Book`）、出力は「実行結果」タブに、ハンドラーのエラーはブックの画面に表示する。`msgBox` などのダイアログとフォームは、通常の実行と同じく画面に表示する（クロスオリジン分離されていないときは既定の応答）。プログラムが変えたブックは、モードを抜けると捨てる。▶ 実行・テストを始めたとき、ブックを読み込み直したときは、実行モードを抜ける。
* 要求の形（`--serve`）: 標準入力に 1 行 1 つの JSON（`{"id", "op", …}`。`op` は `start`・`run`・`activate`・`select`・`enter`・`doubleClick`・`rightClick`・`control`・`macro`。`run` は `entry`（`Module.proc`、フォームの `<Form>.show`）のマクロを実行する。`start` の応答は `entries`（実行できるマクロの一覧）を持つ）。応答は標準出力に、`\u001eRAS ` で始まる 1 行の JSON（`ok`・`error`・`errors`（ハンドラーのエラー）・`cancel`・`where`（アクティブなシートと選択範囲）・`rev`（ブックの版）・`controlsRev`（コントロールの状態の版））。`control` は `action`（`{ index }`・`{ part }`）と `text`、`macro` は `action` も取る。プログラムが出力した行はその前に出る。標準入力を閉じると終了する。

#### 14.10.11 RAS on web

`ras pack --web` で書き込んだブック（§14.9.7）を、Excel の無い環境のブラウザーで開き、マクロを動かすページ。プレイグラウンドと同じ wasm（コンパイラーと Excel 互換レイヤー）で動き、ブックもソースも外へ送らない。サイトではプレイグラウンドの `app/` に置く。

* **ホーム:** ブックを開く前のページは Excel のホームにあたる。上の帯に［空白のブックを作成］と［開く…］があり、その下に最近使ったブック（File System Access API で開いた・保存したもの。最大 30 件、名前で絞り込める）を開いた時刻とともに並べ、クリックでもう一度開く（ブラウザーが読み取りの許可を求めることがある）。空白のブックは 1 シートの `Book1.xlsx`（2 つ目からは `Book2.xlsx`…）で、保存すると保存先を尋ねる。［空白のブックを作成］はリボンの［ファイル］メニューにもある。ブックを指定して開いたページ（ハイパーリンクの `#open=<キー>`、OS のファイルの `?launch=file`）は、初めからホームを表示せず、読み込みが終わるまで「開いています」の表示だけを出す（開けなければホームに戻る）。
* **開く:** ［開く…］（Ctrl+O）かドロップで開く。File System Access API のあるブラウザーでは、開いたファイルに上書き保存できる。開いただけではコンパイルも実行もせず、マクロを止めて表示する（Excel の保護ビューにあたる）。ページの上のバー（マクロの確認・注意）は × で閉じられる。シートの画面の上にドロップしても開く。
* **アプリとして:** ページはインストールできる（PWA。`app/manifest.webmanifest`）。インストールしたウィンドウは Excel のようにタイトル バーをページが描く（`display_override` の `window-controls-overlay`。ロゴとブック名の帯でウィンドウを動かせ、OS のタイトル バーは出ない）。インストールすると、OS の `.xlsm`・`.xlsx` をこのページで開ける（`file_handlers`。ファイルの関連付けを受けたブックは上書き保存できる）。サービス ワーカーは読み込んだファイルを覚えておき（キャッシュ `ras-offline`。ネットワークを先に使うので、新しいビルドはすぐ使われ、前のビルドのファイルは捨てる）、一度開いたページはオフラインでも開いてマクロを動かせる。
* **版ごとのページ:** サイトは、前のマイナー版ごとに最後のリリースのページを、そのまま `app/<メジャー>.<マイナー>/app/` に残す（リリースに付けた `ras-web-v<版>.zip`。一覧は `app/versions.json`）。最新のページは、開いたブックの埋め込みの `ras`（§14.9.7。どの `ras` が書き込んだか）のマイナー版が自分と違い、その版のページがあれば、ブックをそのページに渡して開き直す（同じオリジンの IndexedDB に置いて、`#open=<キー>` で開く。渡されたページは取り出したら消す）。そのページは、書き込んだ版のコンパイラーと互換レイヤーでマクロを動かす。埋め込みの外側の形式（XML と `manifest.json` の `format`・`ras`）は版をまたいで変えない。
* **マクロを有効にする:** 埋め込みのあるブックでは「セキュリティの警告: このブックにはマクロが含まれています」のバーを出し、［マクロを有効にする］で、埋め込まれたソースをコンパイルし（`ras.toml` の `workbook` を開いたブックにして）、§14.10.10 の実行モードでプログラムを起動する（`Workbook.Open` が起きる）。「次からこのブックでは確認しない」を選ぶと、埋め込みの `sha256` をブラウザーに覚え、次からは確認せずに有効にする（ソースが変われば聞き直す）。鮮度（§14.9.7）の注意もバーに出す。コンパイル エラーのときは、マクロなしで開いたまま、書き込んだ `ras` の版と今の版、エラーを出す（新しい `ras` で `ras pack --web` し直すと直る）。
* **Excel として使う表示:** 開発ではなく利用のためのページなので、非表示のシートはタブを出さない（Excel と同じく、タブの右クリックの「再表示…」で表示に戻せる。`xlSheetVeryHidden` のシートは出さない）。シートの画面にフォーカスがあっても、Ctrl+S（保存）・Ctrl+Shift+S（名前を付けて保存）・Ctrl+O（開く）・Alt+F8（マクロ）・Alt+F11（コード）はページの操作になる（ブラウザーのページの保存などにはならない）。マクロや編集でブックが変わったときは、シートの画面を作り直さず、ブックの表示のデータ（`ras book view` の `DATA`）を画面に送り、変わったシートだけを描き直す（変わっていないシートは名前だけを送る）。変わったのがセルの内容と書式だけのとき（セルへの入力、セルの書式、マクロのセルへの書き込みと、その再計算）は、そのセルだけを送り、そのセルだけを描き直す（条件付き書式のあるシートは、条件付き書式の結果が変わったセルも一緒に送る。グラフやセルにリンクしたコントロールが読むセルが変わったときと、変わったセルが 100,000 を超えるときは、シートごと描き直す）。マクロを有効にする前のセルの書式は、行全体・列全体・シート全体に付けるものも、ブックのファイルを書き直さずに開いたままのブックに加える（行全体・列全体の書式は、Excel と同じく行・列の書式として持ち、シートの最後の行・列までセルを作らない。行全体・列全体の書式のクリアも同じ。行全体・列全体ではない範囲は 500,000 セルまで、行全体は 200,000 行まで、範囲の中の使っているセルは 2,000,000 まで。それを超えるとファイルを書き直す）。そのうち、表示する文字が変わらない書式（フォント・塗りつぶし・罫線・配置・保護）だけを変えたときは、セルの内容は送らず、セルごとに 4 つの数（行・列・スタイルの番号・表示形式の番号。`restyled`）だけを送り、画面は持っているセルの見た目だけを差し替える（2,000,000 セルまで。表示形式・セルのスタイルを変えたときは、セルごと送る）。マクロを有効にする前の行の高さ・列の幅の変更（非表示の行・列を含まない 4,096 行・列まで。すべての行・列の変更は除く。フォントを変えたセルの行の高さの自動調整は 200,000 行まで）も、ブックのファイルを書き直さずに開いたままのブックに加え、行と列の大きさだけを送る（図形のあるシートは、シートごと描き直す）。マクロを有効にする前のセルのコピーと貼り付け・形式を選択して貼り付け（列幅を除く）・フィル・オートフィル・範囲の書式のクリア・セルの結合と解除（行全体・列全体ではない、20,000 セルまでの範囲）も、開いたままのブックに加え、変わったセルと結合セルだけを送る。ブックのファイルを書き直す編集のうち、セルの位置が変わらないもの（行・列の非表示と再表示、フィルターの設定・解除・絞り込み、セルの移動など）は、ファイルを書いたあと、変わったセルと行・列・結合セル・フィルターの状態だけを送る（変わったセルが 100,000 を超えるとき、図形のあるシートで行・列の大きさが変わるときは、シートごと描き直す）。行・列・セルの挿入と削除と並べ替え（その元に戻すとやり直しも。マクロを有効にする前も、マクロが動いている間も）は、行や列がずれたこと（並べ替えは行や列の新しい順）だけを送り、ページは持っているセルを動かしてから、変わったセル（動いた数式と、計算で値の変わったセル）だけを受け取る（10 万セルを超える範囲の並べ替えでも、送るのは数式のセルだけ。オブジェクト・入力規則・条件付き書式の位置は、ずれたあとのブックから描き直す）。シートごと描き直すとき、変わったシートのデータは JSON の文字列のまま画面に送る（`{ name, text }`）。リボンのタブ・スクロールの位置・選択・開いている作業ウィンドウや検索はそのまま残る。画面を作り直すとき（マクロの有効化・モードの切り替え・ほかのブック）も、選んでいたリボンのタブやスクロールの位置を保つ（フレームは自分では覚えられないので、ページが預かって次の画面に渡す）。
* **大きなシート:** 表示は 1 シート 100,000 行 × 1,000 列まで（`ras book view` は 500 行 × 100 列）。グリッドは見えている範囲の行と列だけを描き、スクロール・セルへの移動（名前ボックス・Ctrl+矢印など）・印刷で、要るところまで描き足す。
* **埋め込みの無いブック:** `.xlsx` と、埋め込みの無い（または壊れた）`.xlsm` は、マクロなしの表計算として開く（編集と保存はできる）。VBA のあるブックでは、開いたときに確かめずに §14.10.12 の変換を行う（試験的）。変換できたら、マクロが VBA で書かれているため RAS に変換して動かすこと、動かないプロシージャ・文の一覧とともに「セキュリティの警告」のバーを出し、［マクロを有効にする］で、変換したプロジェクトを埋め込まれたソースと同じように動かす（ブックは書き換えない。変換の結果は保存しない）。変換できないとき・変換した結果をコンパイルできないときは、その旨を出してマクロなしのままにする。
* **実行:** シートでの操作・ボタン・コントロール・`Application.OnTime` は §14.10.10 のとおり。［マクロ…］（Alt+F8）は、実行できるマクロの一覧から選んで実行する（`--serve` の `run`）。`msgBox`・`inputBox`・ユーザーフォームはページに表示する（クロスオリジン分離が要る。分離されていないときはマクロを有効にできず、再読み込みを促す）。`debug.print` の出力とハンドラーのエラーは［出力］のパネルに出す。
* **コードの編集:** Excel の VBE にあたるエディター（`app/editor.html`）で、埋め込まれたソースを編集できる。タイトル バーの［コード］・リボンの［表示］>［コード］・［ファイル］の［コード］・Alt+F11（シートの画面にフォーカスがあっても）で開く。エディターは、ブックの左に並べる（プレイグラウンドのソースと出力の並び。境界はドラッグで動かせる）か、別のタブに出すかを、エディターのボタンで切り替えられる（選んだほうを次からも使う。ページを読み込み直すと、開いていた別のタブはそのページにつながり直す）。エディターはプレイグラウンドのもの（補完・ホバー・パラメーター情報・問題・フォーム デザイナー）で、ほかに［問題］・［イミディエイト］（`debug.print` の出力とエラー。エラーの `src/…:行` はその行へのリンク）・［VBA］（保存したときに書き込む VBA）を持つ。ページとは `postMessage`（`{ rasVbe }`）でやり取りし、ソースはページが持つ（編集はそのたびにページに送る）。
  * ［実行］（F5）は、カーソルのある関数（引数の無い `export function` などの実行できる関数）を実行し、カーソルが関数の中に無いときは一覧から選ぶ。まだ反映していない編集があれば、先に反映する（下の「即時反映」）。マクロを有効にしていないときも、ここでの実行は有効にすることにあたる。［実行］の ▼ の［デバッグ実行（開発者ツール）］（F8）は、同じ関数を、入口の最初の文で止まるように実行する（`--serve` の `run` に `debug: true`。デバッグビルドが入口に置く `debugger;` が `$rt.breakOnEntry` を見る。ブラウザーの開発者ツールが開いていなければ止まらない）。
  * **即時反映:** マクロを有効にしているときは、ソースの編集（VBA のプロジェクトの編集は、それを変換し直した RAS）を、Excel の VBE のように、［マクロを再起動］しなくても反映する。最後の編集から少し（0.7 秒）たったら、ページはソースをコンパイルし、エラーが無ければ、プログラムを終えて新しいプログラムを起動し直す（`Workbook.Open` は起こさない。モジュールの変数は初めに戻る。ページのブックはそのまま）。フォームを表示しているときと、プログラムがページの答えを待っているとき（マクロの実行中: メッセージボックス・`InputBox`・ファイルのダイアログなど）は、反映を待ち、それが終わってから反映する。エラーがあるときは、前のプログラムのまま動かし、エディターの状態にそのことを出す（「マクロ実行中（エラーのため編集前のソース）」）。待っている間も「マクロ実行中（終わると編集を反映）」と出す。
  * ［マクロを再起動］（Ctrl+Shift+F5）は、プログラムを終えて、編集したソースをコンパイルし直して起動する（`Workbook.Open` がもう一度起き、モジュールの変数は初めに戻る）。エラーがあるときは起動せず、そのことをバーに出す。
  * ソースを編集したブックの［保存］は、`ras pack --web` と同じく、ソースをコンパイルした VBA をブックに書き込み（RAS が作ったモジュールと同じ名前のモジュールを置き換える）、ソースを埋め込み直す（`.xlsx` は `.xlsm` で保存する）。ソースにエラーがあるときは保存しない。確認を省くブックは、保存した後のブックも確認を省く。
  * 埋め込みの無いブックでは［マクロを作る］で `ras.toml` と `src/module1.ras` を作り、RAS でマクロを書ける（VBA のモジュールはそのまま残る）。テスト（`test/`）は埋め込まれないので、作れない。VBA を変換したソース（§14.10.12）と、ここで書き込めないファイル（フォームの画像など）を含む埋め込みは、読み取り専用で表示する（フォームはデザイナーで表示する）。
  * **VBA のプロジェクト:** マクロが VBA のブック（RAS のソースの埋め込みが無く、VBA プロジェクトがあるもの）では、プロジェクトの上の［VBA］・［RAS］で、ブックの VBA のプロジェクトと、それを変換した RAS のソース（§14.10.12。読み取り専用）を切り替えて表示する（［VBA］から始め、選んだほうを次からも使う）。VBA のプロジェクトは VBE のように Microsoft Excel Objects・フォーム・標準モジュール・クラス モジュールに分けて並べ、各モジュールのコード（先頭の `Attribute` の行を除く）を編集できる（モジュールの追加・名前の変更・削除はできない）。編集した VBA はそのたびにページに送り、ページはブック全体の VBA を変換し直して（`convertVba` に編集したモジュールのコードを渡す）、変換した RAS をマクロのソースにする（まだ変換していなければ、これで変換したことになる）。下のパネルは、VBA のモジュールを開いているときは［RAS］（そのモジュールを変換した RAS。カーソルのあるプロシージャを変換した関数を選んで表示する）になる。変換できない文・プロシージャは、VBA のその行に警告として出す。［実行］（F5）は、カーソルのあるプロシージャを変換した関数を実行する。デバッグビルドのソースマップは、変換した RAS の行を VBA の行に付け替える（`convertVba` のモジュールの `lines`: 変換した RAS の各行が変換された VBA の行。VBA の行に付けた位置は、その行の字下げの後。VBA の行が無い行（`import` や変換が足した補助関数）は RAS のまま）。開発者ツールのソースには VBA のモジュールが `ras://VBAProject/<モジュール名>.bas`（クラスとドキュメントは `.cls`、フォームは `.frm`）で出て、ステップ実行・ブレークポイント・エラーの位置は VBA の行になる。［イミディエイト］のエラーの `src/…:行` も、VBA のモジュールとその行へのリンクになる。［保存］は、編集したモジュールのコードをブックの VBA に書き込む（`writeVba`。`Attribute` の行・フォームのデザイン・ほかのモジュールはそのまま。ソースは埋め込まない）。
  * **VBA の編集:** VBA のモジュールの編集は、コンパイラーの `vbalang`（wasm の `VbaAnalysis`。プロジェクトの全モジュールのコード、フォームとシートのコントロールを渡す）が答える。型の情報は同梱の型定義（`*.d.ras`。VBA・Excel・Office・MSForms・Scripting などのライブラリ）の名前を型ライブラリの綴りで使い、プロジェクトの宣言はモジュールのコードを読んで（書きかけの文も）得る。
    * 補完: `.` の後は、その前の式（名前・メンバー・引数付きの呼び出し・既定のメンバー `Worksheets("a")`・`With` の対象）の型のメンバー（プロパティ・メソッド。ドキュメント モジュールは `Worksheet`・`Workbook`、フォームは `UserForm` とコントロール、クラスと標準モジュールは `Public` のもの）。変数の型は、`Dim … As` の型、それが無い・`Variant`・`Object` のときはカーソルより前で最後に `Set`（または代入）した式の型、それも無ければ `For Each` で回る集まりの要素の型（`CreateObject("ProgID")` は §14.10.8 の ProgID の型）。名前を書いている途中は、プロシージャの引数・変数・ラベル、モジュールとほかの標準モジュールの `Public` な宣言、モジュール名、ライブラリの関数・オブジェクト・定数と、文の始めにはキーワードとブロックの雛形（`If … Then … End If` など）、式の中では演算子などのキーワード。`As`・`New`・`Implements` の後は型、`Exit`・`End`・`Option`・`On Error` などの後は続くキーワード、`GoTo`・`Resume` の後はラベル、`CreateObject("` の後は ProgID。呼び出しの引数では、名前付き引数（`Title:=`）と、その引数の型が列挙なら列挙の値（`=`・`<>` の右も、左辺が列挙なら同じ）。語を書かずに開いたとき（空白・`(`・`,`・`=` の後）は、列挙の値・続くキーワード・型だけを出す。コメントと文字列の中では出さない。
    * ホバーは宣言を VBA の書き方（`Function Cells([Row], [Col]) As Range`。省略できる引数は `[ ]`）で、説明とともに出す。パラメーター情報は、括弧の中のほか、括弧の無い呼び出し（`MsgBox "a", ` や `rng.Copy Destination:=`）でも出す。F12・Ctrl+クリックは、プロジェクトのプロシージャ・変数・定数・型・列挙・ラベルの宣言に移る。
    * カーソルが行を離れると、その行のキーワードと名前の大文字・小文字を VBA の綴り（キーワード、ライブラリの名前、プロジェクトの宣言のとおり）に直す（文字列とコメントは除く）。行の字下げは VBE のもの（ブロックごとに 1 段。`Select Case` の `Case` は 1 段、その中は 2 段。` _` で続く行は 1 段深く）。ブロックを開く行（`Sub`・`Function`・`Property`・`If … Then`・`For`・`Do`・`While`・`With`・`Select Case`・`Type`・`Enum`）の行末で Enter を押し、そのブロックが閉じていなければ、閉じる行（`End Sub`・`Next` など）を足す（プロシージャ名の後に `(` が無ければ `()` も足す）。プロシージャとブロックは折りたためる。ハイライトは、キーワード・型・宣言する名前・VBA の関数・ライブラリのオブジェクト・定数（`vb`・`xl`・`mso` などで始まる名前）・数値（`&H`・日付リテラルも）・ラベル・`#If` などの行を分ける。
* **リボン:** ブックのリボン（`customUI`。§12.5 の `ribbon.xml`）のタブを Excel のタブの後ろに足し、`idMso` の組み込みのタブ（`TabHome`・`TabInsert`・`TabPageLayoutExcel`・`TabFormulas`・`TabData`・`TabReview`・`TabView`）に書いたグループはそのタブに足す（`startFromScratch` は組み込みのタブを隠す）。描くコントロールは `button`・`toggleButton`・`checkBox`・`labelControl`・`separator`・`box`・`buttonGroup`・`menu`（`menuSeparator`）・`splitButton`・`dropDown`・`comboBox`・`editBox`・`gallery`・`dialogBoxLauncher`。マクロを有効にした後は、コールバックを `--serve` の `ribbon` の要求で呼ぶ: 最初に `onLoad`（`Office.IRibbonUI` を渡し、`ribbonUI()` もそれを返す）、`getLabel`・`getEnabled`・`getVisible`・`getPressed`・`getScreentip`・`getSupertip`・`getText`・`getShowLabel`・`getSelectedItemIndex`・`getSelectedItemID`・`getItemCount`・`getItemLabel`・`getItemID` の値、クリックで `onAction`（トグル ボタンとチェック ボックスは押された状態、ドロップダウンとギャラリーは項目の ID と番号を添える）、ボックスへの入力で `onChange`。値はページが覚えておき、プログラムが `Invalidate`・`InvalidateControl` を呼んだら全部を呼び直す。`ActivateTab` はそのタブを出す。マクロを有効にする前は XML のとおりに描き、クリックすると「マクロが有効になっていない」と出す。
* **キー:** `Application.OnKey` で決めたキー（`"^m"`・`"+{F2}"`・`"~"` など）をシートの画面で押すと、そのマクロが動く（`--serve` の `key`。`""` に決めたキーは何もしない）。セルの編集中は動かない。Ctrl+S などのページの操作より優先する（Excel と同じ）。
* **パス:** プログラムに見えるパスは Excel と同じ Windows のパス（`C:\project\Book.xlsm`・`C:\files\report.xlsx`。`\` で区切る）。ページはファイルを POSIX のパスで持ち（`/project/Book.xlsm`）、プログラムが渡すパスはどちらの形でも受け取る（ドライブは無視する）。プログラムの世界の `process.platform` は `win32`、`path` は Windows のパス。
* **ファイル:** `Application.GetOpenFilename`・`FileDialog`（開く・ファイルの選択）は「マクロがファイルを開こうとしています」のダイアログを出し、［選ぶ…］でブラウザーのファイル選択を開く（ブラウザーではファイルの選択に利用者のクリックが要るため）。選んだファイルは `C:\files` に置いて、そのパスを返す（`MultiSelect` なら配列。`ThisWorkbook.Path` とは別のフォルダー）。中身はプログラムが読んだときに、ページから Worker に分けて渡す（ダイアログの共有バッファーで同期して読む）。`FileDialog` のフォルダーの選択は、［フォルダーを選択］で利用者のフォルダー（`showDirectoryPicker`、無いブラウザーでは `webkitdirectory`）を選ばせ、その中のファイル（サブフォルダーも）を `C:\files\<フォルダー名>` に置いてそのパスを返す（ファイルは同じく読んだときに渡す）。`GetSaveAsFilename`・`FileDialog`（名前を付けて保存）は名前を聞き、`C:\files\<名前>` を返す。プログラムが書いたファイル（`SaveAs`・`SaveCopyAs`・`fs`・`Open … For Output` など。`C:\tmp` は除く）は、［ファイル］の［マクロが作ったファイル］からダウンロードできる。`showDirectoryPicker` で選んだフォルダー（`mode: "readwrite"`。ブラウザーが編集の許可を確かめる）の下に書いたものは、要求のたびに（プログラムの処理の区切りごとに）、書いた順にそのフォルダーに書く（`app/folders.ts`。サブフォルダーは作る。消す・名前を変えるのは反映しない）。許可が無くなっていれば書かずに知らせ、ダウンロードできるまま残す。最後に選んだフォルダーは IndexedDB（`ras-web-folders`）に覚え、次のフォルダーの選択で［前回のフォルダー（名前）を選択］として選べる（許可が無ければそのクリックで求める）。インストールしたアプリ（PWA）では、Chrome が編集の許可を残せる（「毎回許可する」）ので、次から確かめずに使える。名前を付けて保存で選んだ名前に書いたものは、すぐにダウンロードする。プログラムの `ThisWorkbook.Save` は、上書きできるときは上書きする。できないとき（ページがファイルを書けない開き方をしたとき）は、ダウンロードもダイアログも出さずに未保存のままにし、［保存］で残せることを知らせる。
* **ほかのブックを開く（`app/links.ts`・`openTab`）:** ブックは 1 つのタブに 1 つ表示する。セルのハイパーリンクの先がブックのファイル（`C:\files\…`、`file:`、ブックからの相対パス）なら、別のタブで RAS on web に開いて、リンクの場所を選択する。このページで選んだファイル・プログラムが書いたファイル・許可の残っている前回のフォルダーのファイルはそのまま開き、ほかは、ファイルへのアクセスを許可するダイアログ（［前回のフォルダーから開く］［最近開いた … を開く］［ファイルを選ぶ…］）を出す。利用者が選んだブックをプログラムが開いたまま処理を終えたとき（`Workbooks.Open`。閉じたもの、ウィンドウを隠したものは除く）は、Excel がそのウィンドウを出すように、そのブックを別のタブで開く。プログラムが変えたブックは、変えたとおりに（未保存として）開く。同じファイルを開いているタブがあれば、新しく開かずにそのタブを前に出す（ファイルが変わっていれば、そのタブで読み直す。プログラムが受け取っていない未保存の編集がそのタブにあるときは、別のタブで開く）。ブラウザーがタブを開かせない、前に出させないとき（クリックから時間がたったとき）は、プログラムが開いたブックではバーに［開く］［表示］のボタンを、リンクではダイアログを出す。
* **直したファイルの渡し直し（`renewals`）:** 利用者がマクロを始めるとき（ボタン・キー・リボン・実行など）、プログラムが読んだブックがそのあと変わっていれば、変わった内容を渡し直す。別のタブで編集したブックは、保存していなくてもそのタブの内容を渡し、Excel などで保存したファイルは読み直す。プログラムが開いたままのブックは、同じオブジェクトのまま中身が替わる。ただし、プログラムが変えて保存していないブックは替えない。ファイルを読み直せるのは、ブラウザーがファイルへのハンドルを渡すとき（Chrome・Edge）で、ほかは、選び直すよう知らせる。同じファイルを選び直したときは、開いているブックをそのまま使い、変わっていれば読み直す。
* **別の Excel:** `CreateObject("Excel.Application")`（§14.10.8）は、同じプログラムを `--excel-instance` で動かす別の Worker を起動する。Worker は待っている間に自分で Worker を起動できないため、ページが起動する（`startExcel`。`Quit` で `endExcel`）。ファイルは起動した Worker と共有する（Windows で Excel どうしが同じファイルを見るのと同じ）: 別の Excel の Worker は、自分のプログラム（デバッグビルド）のほかのファイルを、共有メモリーでの同期呼び出し（`runtime/channel.ts`）で起動した Worker に求める（`runtime/sharedfs.ts`）。起動した側は、待つ間（`pause`・`Application.Wait`・`DoEvents`・ページのダイアログを待つ間）と何もしていない間に答える。Excel どうしの呼び出し（§14.10.8 のファイルでのやり取り）も、この共有したファイルで行う。別の Excel のフォームとメッセージボックスは、起動した Excel のページに出る。その `debug.print` は出さず、エラーは［出力］に出す。
* **印刷:** ［ファイル］の印刷プレビュー（Ctrl+P）は、ページ設定のとおりのページを 1 枚ずつ見せ、［印刷］でブラウザーの印刷ダイアログに渡す（用紙の大きさは `@page` で指定する）。プログラムの `Worksheet.PrintOut` はそのシートのページをブラウザーの印刷ダイアログに渡し（`From`・`To` はページの範囲。`Preview:=True` は先に印刷プレビューを出す）、`Worksheet.PrintPreview` は印刷プレビューを出す（どちらもそのシートを表示してから。プロジェクトのブックのシートだけ）。Excel の無いデバッグ実行・テスト（§14.10.8）では、印刷するシートを出力に書いて（`[PrintOut] Book.xlsx!Sheet1`）何もしない。
* **編集:** マクロを有効にした後は、プログラムが持つブック（互換レイヤーの `Book`）だけが正で、ページの編集はすべてそこに加わる。プログラムは止まらず、モジュールの変数も残る。
  * セルへの入力と削除（どのセルにも同じ文字列のもの）は、互換レイヤーでセルに入力し（`--serve` の `enter`）、`Change` が起きる。ブックのファイルは書き出さない（ファイルは、保存・下の「それ以外の編集」・しばらく操作が無いときに、プログラムが持つブックから作る）。
  * セルの書式（行全体・列全体・シート全体に付けるものと、行全体・列全体の書式のクリアも。範囲の大きさの上限は、上の「Excel として使う表示」のマクロを有効にする前と同じ）は、プログラムが持つブックにそのまま付ける。`Change` は起きない（Excel と同じ）。画面には、マクロを有効にする前と同じく、変わったセルだけを送る（表示する文字が変わらない書式は `restyled`）。
  * それ以外の編集（貼り付け・フィル・範囲の書式のクリア・行と列の挿入と削除・並べ替え・シートの追加と名前の変更・図形の移動など）は、今のブックのファイル（プログラムのセルに、図形・VBA プロジェクトなど互換レイヤーが書き出さない部分をファイルから写したもの）に `ras book edit` と同じ編集をして、プログラムに読み込み直させる（`--serve` の `reload`）。プログラムが持つブックとシートのオブジェクトはそのままで（シートは名前、無ければコード名で対応させる）、セルの内容を変えた編集（貼り付け・値の貼り付け・フィル・オートフィル・移動・挿入と削除・並べ替え・重複の削除・区切り位置）では、変わった範囲に `Change` を起こす（1 シートにつき 1 回）。
  * 元に戻す・やり直しは、入力とセルの書式ではそのセルを前の内容と書式に戻し、それ以外の編集では編集の前のブックのファイルを読み込み直す（どちらも `Change` は起こさない）。マクロがブックを変えたとき（マクロの実行、ボタンのクリック、`Change` 以外のイベントのハンドラー、`Application.OnTime`）は、元に戻す履歴を消す（Excel と同じ）。入力で起きた `Change` のハンドラーが、入力したセルのほかにも書き込んだときも、履歴を消す（Excel と同じ。入力したセルだけを書き換えるハンドラーなら、入力と一緒に元に戻る）。それ以外の編集で起きた `Change` のハンドラーが変えた分は、その編集と一緒に元に戻る。マクロを有効にしたときと、プログラムが終わった・止まったときも、履歴を消す。
  * リボンの右端のスイッチは **デザイン** と **実行** になる。どちらでもプログラムは動いたままで、違いは図形・ボタン・コントロールのクリックの扱いだけ（Excel のデザインモード）。実行モードではクリックでマクロとイベントが動き、デザインモードでは選択して動かせる。セルへの入力の `Change` はどちらのモードでも起きる。
  * プログラムが終わった・止まったときは、その時点のブックのまま、マクロを止めて編集を続ける。
* **保存:** ［保存］（Ctrl+S。Ctrl+Shift+S は名前を付けて保存）で、今のブック（実行中ならプログラムが持つブック）を保存する。上書きできないブラウザーではダウンロードする。保存するファイルには、ファイルの VBA プロジェクト（`vbaProject.bin`）・リボン（`customUI`）・埋め込みと、シートの図形・フォームコントロール・ActiveX コントロール（シートの `<drawing>`・`<legacyDrawing>`・`<controls>` と、それが指すパーツ。互換レイヤーが書き出したシートに無いものだけ）を写し直す（互換レイヤーの書き出しはこれらを持たないため）。VBA の署名は写さない。保存していない変更があるときは、閉じる・ほかのブックを開く前に確認する。
* **セキュリティ:** ほかの人のブックのコードを動かすため、次のとおりにする。動くのはコンパイラーが埋め込まれたソースから作った JavaScript だけで、ブックに JavaScript は入れない。ランタイムの名前でのメンバーの解決（`any` の値のメンバー、`CallByName`）は、互換レイヤー・RAS のクラス・構造体の名前だけを通し、`constructor`・`__proto__`・`prototype` と、JavaScript の `Object`・`Function` から継承したメンバーには届かない。プログラムが動く Worker には、サービス ワーカー（`sw.js`）が Content-Security-Policy を付け、ネットワーク（`fetch`・`XMLHttpRequest`・`WebSocket`）とほかのスクリプトの読み込みを止める。シートの画面のフレームは `sandbox` で、ページのストレージに届かない。ページがブラウザーに覚えるのは、確認を省くブックのハッシュだけ。選んだファイルは Worker のネットワークを開けずに渡す（Worker の `connect-src` は `'none'` のまま）。
* **制限:** リボンの画像（`imageMso`・`image`・`getImage`）は描かず、どのボタンも同じ印で表す。`dynamicMenu`（`getContent`）は開かない。埋め込みのあるブックの手書きの VBA は動かない（埋め込みの無いブックの VBA は §14.10.12）。`Range`・`Workbook`・`Sheets` の `PrintOut`・`PrintPreview` は無い（エラー 438）。版ごとのページは、この仕組みを入れた後のリリースから（それより前のリリースにはページの zip が無い）。

#### 14.10.12 ブックの VBA をそのまま動かす（試験的）

`ras pack --web` で書き込んでいないブック（RAS のソースを持たない、VBA だけのブック）のマクロを、VBA → RAS の変換（§14.7.1）と RAS → JavaScript の変換（§14.10）をつないで、Excel なしで動かす。`ras run --vba <ブック>`（§14.13）と RAS on web（§14.10.11）が使う。取り込み（§14.7.1）と違い、結果を人が直すことはなく、ブックにもプロジェクトにも何も書かない。

* **変換の単位:** 標準モジュールは `src/<名前>.ras`、クラス モジュールは `src/<名前>.ras` の `class`、シート・`ThisWorkbook` のモジュールは `objects/<コード名>.ras`、ユーザーフォームは `forms/<名前>.form.json` とコードビハインドにする。`ras.toml` は、`workbook` をそのブックのファイル名、`target.codepage` を VBA プロジェクトのコード ページにし、`target.vba-run = true` にして作る。コードの無いモジュールは変換しない。RAS のモジュール名にできない名前（`mod_Util` など）の標準モジュール・クラス モジュールは変換しない（変換の結果に表示する）。
* **変換できない文:** 取り込みはその文のあるプロシージャ全体を `vba` ブロック（§14.7.4）にするが、ここではその文だけを、実行時エラーを起こす文（`throw new Error("VBA の `…` は変換できないため実行できません（理由）")`）にし、プロシージャの残りは変換する。その文に届くまでの処理は動く。元の VBA の行は、その上に `// VBA: 理由` のコメントとして残す。
* **コンパイルできないプロシージャ:** 変換したファイルをすべて合わせて型チェックし、取り込みと同じ型に基づく書き換え（§14.7.4）をした後もエラーの残るプロシージャは、`vba` ブロックにする（呼び出すと実行時エラーになる）。`vba` ブロックにできないもの（クラスのメソッド、`Property`）は、本体をエラーを起こす文だけにする。`Declare` した関数を呼ぶプロシージャは `vba` ブロックにせず、その呼び出しがエラーになる。
* **結果:** 変換したファイルと、モジュールごとの結果（変換したプロシージャ、変換できない文のあるプロシージャとその文・理由、動かないプロシージャ、宣言部で変換できなかったもの）を返す。プロシージャの外（宣言部）にコンパイル エラーが残るときは、何も実行できない（エラーを表示する）。
* **制限:** フォームの画像は表示しない。Excel 互換レイヤー（§14.10.8）に無いメンバー、`Declare` した DLL 関数、互換レイヤーが代わりを持たない COM オブジェクト（§14.10.5）は実行時エラーになる。`AddressOf`、ユーザー定義型どうしの `LSet` などは「変換できない文」になる。`Class_Terminate` は下の場合だけ呼ばれる（参照の数は数えない）。意味論の違い（§14.10.5）はデバッグ実行と同じ。
* **ブロックに書けない流れ（状態機械）:** 取り込みがブロックにできない文（§14.7.3: ブロックの中へ飛ぶ `GoTo`、行番号への `GoTo`、`GoSub` / `Return`、`On n GoTo` / `On n GoSub`、`Resume` / `Resume Next`、決まった形でない `On Error`）のあるプロシージャは、本体を状態機械にする。文の並びを `switch` の `case`（状態）に分け、ジャンプは状態の番号を入れて繰り返しをやり直す（`pc = 3; continue flow;`）。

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

  * ジャンプに関わる `If` / `Select Case` / `For` / `Do` / `With` は条件付きのジャンプに分解する（ジャンプに関わらないものはブロックのまま 1 つの状態に入る）。`For Each` は、先に要素を配列に取ってから添字で回す（回している間にコレクションを変えても、回す要素は変わらない）。`Dim` と `Const`、`Dim` の無い変数（`any`）は、プロシージャの先頭で宣言する。
  * `GoSub` は戻る状態の番号を配列に積んでから飛び、`Return` はそれを取り出して戻る。`On n GoTo a, b` は `n` が 1 なら `a`、2 なら `b` へ飛び、それ以外は次の文へ進む。
  * `On Error` か `Resume` のあるプロシージャは、文 1 つを 1 つの状態にし（状態の番号が、エラーの起きた文を表す）、`switch` を `try` で囲む。`catch` は、`On Error Resume Next` が効いていれば次の状態へ進み、`On Error GoTo <ラベル>` が効いていればエラーの起きた状態を覚えてハンドラの状態へ飛ぶ。どちらでもないとき、およびハンドラの実行中のエラーは、呼び出し元へ伝える。`Resume` は覚えた状態、`Resume Next` はその次の状態、`Resume <ラベル>` はラベルの状態へ飛ぶ。`On Error GoTo 0` はハンドラを外し、`On Error GoTo -1` はハンドラの実行中であることを取り消す。条件の評価でエラーになった `If` は、VBA と同じく `Then` の中へ進む。
  * `Err.Number` / `Err.Description` / `Err.Source` は、捕まえたエラーの値を返す（JavaScript での実行では、`catch (e)` で捕まえたエラーと、`try { … } catch { resume; }` の中で失敗した文のエラーを `err` に入れる。`err.clear()`、`On Error`、`Resume` で消える）。
* **`Err` が消えるとき:** VBA と同じく、`On Error` の文、`Resume`（ブロックにした `Resume <ラベル>` を含む）、ハンドラの中の `Exit Sub` / `Exit Function` / `Exit Property` で `err` を消す。
* **`Debug.Print`:** VBA と同じ書式で出力する（変換したプロジェクトに足すモジュール `src/RasVbaPrint.ras` の `vbaDebugPrint` を呼ぶ）。数値は前に符号の分の空白（負なら `-`）、後ろに空白 1 つ（`Debug.Print 5` は ` 5 `）、日付は後ろに空白 1 つ、真偽値は `True` / `False`、`Null` は `Null`、`Empty` は空、エラー値は `エラー 2042`。`;` は間に何も入れず、`,` と引数の無い `Tab` は 14 文字ごとの次の桁へ（文字数で数える）、`Spc(n)` は空白 n 個、`Tab(n)` は n 桁目へ（行がそこを過ぎていれば次の行の n 桁目へ）。最後が `;` か `,` の `Debug.Print` は行を終えず、次の `Debug.Print` が同じ行に続ける。Excel 2021（日本語）の `Print #` が書くものと突き合わせている。
* **`End`:** プログラム全体を終える（`vbaEnd()`。`target.vba-run` のプロジェクトだけで使える関数）。`On Error` のハンドラも `On Error Resume Next` も受け取らず、外から呼んだところ（`ras run`、マクロの一覧、イベント、フォームのボタン、`OnTime`）まで戻って、エラーにせずに終わる。VBA と同じく、モジュールの変数を最初の値に戻し、フォームを `QueryClose`・`Terminate` なしで閉じ、次のマクロでプロジェクトを初期化し直す。
* **`Option Explicit` の無いモジュール:** 宣言していない名前（型チェックで見つからないもの）は、それを書いたプロシージャごとの変数（`Variant`。最初は `Empty`）にする。呼び出しの形の名前とライブラリの定数の形の名前（`xlUp`・`msoBarPopup` など）は除く。
* **`Option Compare Text`:** そのモジュールの文字列の比較（`=`・`<>`・`<`・`>`・`<=`・`>=`、`Select Case`、`Like`）と、比較方法を省略した `InStr`・`InStrRev`・`StrComp`・`Replace`・`Split`・`Filter` を、テキストの比較にする（Excel 2021 で確かめたとおり、どれも従う）。テキストの比較は日本語版 Excel と同じく、大文字と小文字、全角と半角、ひらがなとカタカナを区別しない（`vbTextCompare` も同じ）。ほかのモジュールは影響を受けない。
* **Office・MSForms の部品:** `MSForms.DataObject`（`CreateObject("new:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")` / `New MSForms.DataObject`。`SetText`・`GetText`・`GetFormat`・`Clear`、`PutInClipboard`・`GetFromClipboard` は実行の中のクリップボード）、`UserForms`（読み込まれているフォーム。0 始まり）、`Application.CommandBars`（メニューとボタンを作って覚えるだけで表示しない。`ShowPopup` は何もしない。ボタンの `Execute` は `OnAction` のマクロを実行する）と `msoBarPopup`・`msoControlButton` などの定数。
* **`&` でつなぐ値:** 実行時に型の分かる値（`Variant`・`Object` のメンバー）は、VBA の `&` と同じ文字列にする（真偽値は `True` / `False`、`Null` は空。`vbaText`）。
* **`Class_Terminate`:** プロシージャのローカル変数で、`New` か `Nothing` だけを入れ、メンバー（`x.Foo`）・`With x`・`Is`・`TypeOf` にだけ使うもの（ほかへ渡さない・代入しないもの）は、VBA の参照の数と同じ時点で `Class_Terminate` を呼ぶ（`vbaTerminate()`）: `Set x = Nothing`、別の `New` を入れたとき（新しいオブジェクトの `Class_Initialize` の後）、プロシージャの終わり（エラーで抜けるときも）。`With New C` は `End With` で呼ぶ。`End` では呼ばない。ほかへ渡したオブジェクト、モジュールの変数・配列・`Collection` に入れたオブジェクトでは呼ばない。Excel 2021 と突き合わせている（`vba/Lifetimes.bas`）。
* **`Optional ByRef`:** 変換したプロジェクトの `ras.toml` は `target.vba-run = true`（`ras run --vba` が作るプロジェクトのためのもの。JavaScript でだけ動かす）にし、RAS では書けない省略可能な `byref` 引数（`E0154`）を許す。省略した引数は、そのプロシージャだけの値（既定値か、型の既定の値）になり、書き換えは捨てられる（VBA と同じ）。
* **変換が作る名前:** VBA の名前は大文字と小文字を区別せず、VBE はプロジェクト全体で 1 つの綴りにする。変換が作る名前（関数の戻り値の変数 `result`、`Workbook_WindowResize` のハンドラ `onWindowResize`、`arrayBase1` など）は、プロジェクトの VBA の綴り（`Result` があればそれ）に合わせ、ほかのモジュールの公開している名前と大文字・小文字だけが違う名前にはしない（`E0430` にしない）。
* **VBA のとおりにするもの:** `Integer`（と `%`）は `short` にする（`TypeName` が `Integer`、32767 を超えるとオーバーフロー）。`\` は両辺を `CLng` と同じく丸めてから割る（`9.9 \ 2` は 5。真偽値どうしの `Mod`・`\` は -1 / 0 で計算して `Integer`）。`Eqv`・`Imp` は真偽値なら `==`・`!a || b`、数値ならビット演算。`For` の終わりと増分は、ループの前に 1 回だけ評価する。`Erl` は 0（行番号の無いプロシージャ）、引数の無い `Error` / `Error$` は `Err.Description`、`Error(n)` はエラー n のメッセージ。`Err` を値として使うと `Number`。
* **Excel との突き合わせ:** `tools/standin-check/vba` の VBA を、Excel で実行した結果と `ras run --vba` の結果で、行の空白まで比べる。既知の違いは数値リテラルの型（VBA は小さい整数が `Integer`、RAS の実行では `Long`）。LibreOffice の VBA 互換テスト（`basic/qa/vba_tests`、関数ごとの `doUnitTest`）も、Excel 2021 と `ras run --vba` で動かして比べる（`tools/standin-check/lo`。2026-12-19: Excel で動く 91 本のうち、86 本が Excel と同じ結果）。
* **条件付きコンパイル:** `#If … #ElseIf … #Else … #End If` と `#Const` は、64 ビットの Windows 版 Excel として決める（`VBA7`・`Win64`・`Win32` は真、`Mac`・`Win16` は偽、定義の無い名前は 0）。選ばれなかった行は変換しない。

### 14.11 ユーザーフォーム（`forms/`）

ユーザーフォームのデザイン（コントロールの配置とプロパティ）をテキストで管理し、Excel を起動せずにブックへ書き込む。ブックにある既存のフォームを取り出すこともできる。デザインの形式、生成処理、デザイナストレージの読み取りは [xlflow](https://github.com/harumiWeb/xlflow)（MIT License, Copyright (c) 2026 harumiWeb）の FormSpec と、その純 Go 実装を移植したもの（`crates/ras-form`）。

#### 14.11.1 ファイル

| ファイル | 内容 |
|---|---|
| `forms/<Name>.form.json` | デザイン。FormSpec（schemaVersion 1。xlflow の FormSpec を元にした JSON 形式）。ファイル名は `form.name` と一致させる |
| `forms/<Name>.ras` | コードビハインド。RAS で書き、フォームのコードモジュールにコンパイルする（§14.11.2）。無ければコードなしとして扱う |
| `forms/assets/` など | `Image` コントロールの画像（BMP / JPEG / PNG / GIF / WebP / TIFF / ICO）。置き場所は任意で、FormSpec からプロジェクトのルート基準の相対パスで参照する |

```json
{
  "schemaVersion": 1,
  "kind": "ras.userform",
  "basis": "designer",
  "form": { "name": "frmInput", "caption": "入力", "width": 240, "height": 180 },
  "controls": [
    { "id": "logo", "name": "imgLogo", "type": "Image", "left": 12, "top": 12, "width": 32, "height": 32, "picture": { "path": "forms/assets/logo.bmp" } },
    { "id": "kind", "name": "cboKind", "type": "ComboBox", "left": 56, "top": 12, "list": ["通常", "お急ぎ"], "selectedIndex": 0 },
    { "id": "name", "name": "txtName", "type": "TextBox", "left": 12, "top": 56, "width": 150, "height": 18, "controlTipText": "氏名" },
    { "id": "ok", "name": "btnOK", "type": "CommandButton", "caption": "OK", "left": 12, "top": 84 }
  ]
}
```

* `kind` は `ras.userform`。
* 座標・サイズはポイント単位で、親コンテナー基準。`form.width` / `form.height` はクライアント領域（MS-OFORMS の `DisplayedSize`）。整数のポイントで 96 DPI の整数ピクセルにならない値（340pt = 453⅓ px など。3 の倍数は常に整数ピクセル）は、VBE が 100% の表示で保存するのと同じく最も近いピクセルに丸めて書き込む。MSForms はクライアント領域のピクセル数と `DisplayedSize` の比でコントロールを置くため、端数があるとコントロールが 1 ピクセルずれる。それ以外の値（別の拡大率で保存されたブックから取り込んだ 349.2pt = 120 DPI の 582 px など）はそのまま書き込む。
* `controls` は平らな配列で、入れ子は `parentId` で表す。コンテナーは `Frame`・`MultiPage`（子は `Page` のみ）・`Page`（親は `MultiPage` のみ）。`TabStrip` のタブは `tabs` 配列に書く。
* 組み込みのコントロール: `Label`・`TextBox`・`ComboBox`・`ListBox`・`CommandButton`・`CheckBox`・`OptionButton`・`ToggleButton`・`SpinButton`・`ScrollBar`・`Image`・`Frame`・`MultiPage`・`Page`・`TabStrip`。RAS 独自のものとして `ProgressBar`（ラベルを組み合わせて書き込む。§14.11.13）と `FilePicker`（テキスト ボックスとボタンの組。§14.11.14）。
* 共通のプロパティ（`left` / `top` / `width` / `height` / `tabIndex` / `zIndex` / `enabled` / `visible`）、種類ごとのプロパティ（`caption` / `text` / `value` / `selectedIndex` / `tabs` など）、見た目（`font` / `foreColor` / `backColor` / `textAlign` / `borderStyle` / `pictureAlignment` / `pictureSizeMode`）の詳細と適用できるコントロールは xlflow の [UserForm Specification](https://harumiweb.github.io/xlflow/reference/userform-spec) に従う。色は `{ "kind": "rgb", "value": "#203040" }`、`{ "kind": "system", "value": "buttonFace" }`、`{ "kind": "ole", "value": "0x8000000F" }` の形で書く。
* 検査結果のコードは `UFY001`（JSON の構文）と `UFV001`〜`UFV028`（`UFV024` はプログレスバー（§14.11.13）、`UFV025` はファイルの選択欄（§14.11.14）、`UFV026` はアンカー（§14.11.16）、`UFV027` はフォームのサイズの最小・最大（§14.11.17）、`UFV028` はプレースホルダー（§14.11.18））。メッセージは日本語。`UFV022`（警告）は、1 行の `TextBox` / `ComboBox` の `height` がフォントの 1 行分に足りないことを表す。MSForms は欄をフォントに合わせて広げないので、Excel では文字が欠け、端に線が残る。必要な高さはフォントの大きさと種類（MS UI Gothic は 1 倍、Meiryo UI は 1.33 倍、Meiryo は 1.6 倍など）から求めた 1 行の高さに、枠と余白の 4.5pt と、入力中（IME の変換中）に Excel がはみ出しと見なして下端に線を描かないための 1 ピクセルを合わせた 5.25pt を足し、1 ピクセル（0.75pt）単位に切り上げたもの。フォントの指定が無いときは MS UI Gothic 9pt として求める。デザイナーは、編集で高さかフォントが変わった欄をこの高さまで自動で広げる。`UFV023`（警告）は、`borderStyle` 1（Single）と 0 以外の `specialEffect` を同時に書いたことを表す。MSForms は縁を 1 つしか描かず、VBE では一方を設定するともう一方が戻る（Single にすると平面、立体にすると枠なし）。書き込みでは `borderStyle` を優先し、`specialEffect` を 0 にする。片方だけ書いたときも VBE と同じく、Single の枠のコントロールは平面で、`specialEffect` を書いた `Image`（新しいものは Single の枠を持つ）は枠なしで書き込む。

xlflow の FormSpec との違い（RAS で使える範囲が広い点）:

| 項目 | RAS での扱い |
|---|---|
| `tag` / `controlTipText` | すべてのコントロールで使える（xlflow では `Page` 以外は `properties` に書く） |
| `anchor` | RAS 独自。親の大きさが変わったときにコントロールが距離を保つ辺（§14.11.16） |
| `form.resizable` / `form.minimumWidth` / `form.minimumHeight` / `form.maximumWidth` / `form.maximumHeight` | RAS 独自。ユーザーによるフォームのサイズ変更と、内側のサイズの最小・最大（§14.11.17） |
| `TextBox` の `placeholder` | RAS 独自。空のボックスに灰色で表示するヒント（§14.11.18） |
| `ComboBox` / `ListBox` の `list` / `selectedIndex` | 書き込みの対象（§14.11.5）。xlflow では取得した値の記録にだけ使う |
| コントロールのプロパティ | 値が 1 つのプロパティを、VBA の同名のプロパティと同じ値で書ける（名前は先頭を小文字にしたもの）。xlflow では `unsupported`。<br>・`TextBox`: `locked`・`multiLine`・`wordWrap`・`autoSize`・`passwordChar`・`scrollBars`・`maxLength`・`enterKeyBehavior`・`tabKeyBehavior`・`enterFieldBehavior`・`autoTab`・`autoWordSelect`・`hideSelection`・`selectionMargin`・`integralHeight`・`dragBehavior`・`imeMode`・`backStyle`・`specialEffect`・`borderColor`<br>・`ComboBox`: `style`（0: DropDownCombo、2: DropDownList）・`showDropButtonWhen`・`dropButtonStyle`・`listRows`・`listWidth`・`listStyle`・`matchEntry`・`matchRequired`・`locked`・`maxLength`・`autoSize` などの編集のプロパティ・`imeMode`・`backStyle`・`specialEffect`・`borderColor`<br>・`ListBox`: `multiSelect`・`listStyle`・`matchEntry`・`locked`・`integralHeight`・`imeMode`・`specialEffect`・`borderColor`<br>・`ComboBox` / `ListBox` の列: `columnCount`（-1 は項目のすべての列）・`columnWidths`（`"72 pt;;1 in"` のように ; で区切った各列の幅。単位は pt（省略時）・in・cm、空の欄と -1 は自動。MS-OFORMS の `MorphDataColumnInfo` の並びに、Excel と同じく最後の列から書き込む）・`boundColumn`・`textColumn`・`columnHeads`<br>・`CommandButton`: `default`・`cancel`・`takeFocusOnClick`・`locked`・`wordWrap`・`autoSize`・`backStyle`<br>・`CheckBox` / `OptionButton` / `ToggleButton`: `tripleState`・`locked`・`wordWrap`・`autoSize`・`backStyle`、`CheckBox` / `OptionButton` は `alignment`・`specialEffect`（0 か 2）、`OptionButton` は `groupName`<br>・`Label`: `wordWrap`・`autoSize`・`backStyle`・`specialEffect`・`borderColor`<br>・`SpinButton` / `ScrollBar`: `min`・`max`・`smallChange`・`orientation`・`delay`、`ScrollBar` は `largeChange`・`proportionalThumb`。`value` は `min` と `max` の間。無効（`enabled: false`）のものは、Excel と同じく矢印も無効（`PrevEnabled` / `NextEnabled` を 0）にして書き込む<br>・`Image`: `specialEffect`・`borderColor`<br>・`Frame`: `specialEffect`・`borderColor`・`cycle`<br>・`TabStrip` / `MultiPage`: `style`（0: Tabs、1: Buttons、2: None）・`tabOrientation`・`multiRow`・`tabFixedWidth`・`tabFixedHeight`（`MultiPage` のものは、その中の隠れた `TabStrip` に書き込む）<br>・`Image`・`Frame`・`TabStrip` と `Page` 以外のすべて: `mousePointer`。フォーカスを受け取るコントロール: `tabStop`<br>・値を持つコントロール（`TextBox`・`ComboBox`・`ListBox`・`CheckBox`・`OptionButton`・`ToggleButton`・`SpinButton`・`ScrollBar`）: `controlSource`（値を連動させるセル。`"Sheet1!B2"`）、`ComboBox` / `ListBox` は `rowSource`（項目を読むセル範囲。`"Sheet1!A2:A10"`。`list` と同時には書けない）。この 2 つはコントロールのサイト（`OleSiteConcrete`）に書き込む<br>長さ（`listWidth`・`tabFixedWidth`・`tabFixedHeight`）はポイント、`borderColor` は色、`passwordChar` は 1 文字の文字列 |
| 書かなかったプロパティ | Excel でコントロールを作ったときと同じ値で書き込む（`ComboBox` はドロップ ボタンを常に表示・`matchEntry` 1、`ListBox` は `matchEntry` 0・スクロール バーあり、`Frame` は `specialEffect` 3、`CheckBox` / `OptionButton` / `ToggleButton` は `backColor` `buttonFace`・`foreColor` `buttonText`、`ToggleButton` は中央揃え、文字を持つコントロールのフォントは下の「フォント」の既定、など）。xlflow は `ComboBox` と `ListBox` を MS-OFORMS の既定値（ドロップ ボタンなし・`matchEntry` 2）のまま書く。取り込み（`ras form pull`）では、これと違う値のものだけを書き出す |
| `CheckBox` / `OptionButton` / `ToggleButton` の `value` | `true` / `false`（`"True"` / `"False"`、0 / 1 / -1 も可）に加えて、どちらでもない状態（VBA の `Null`）を `"Null"` と書ける。`tripleState` は、Excel が保存するのと同じく MS-OFORMS の `MultiSelect` の欄に書き込む（仕様書には格納場所の記載が無い） |
| フォームのプロパティ | `form` に、VBA の UserForm の同名のプロパティを同じ値で書ける。<br>・デザイナブロック（`VBFrame` ストリーム。[MS-OVBA] 2.3.5）に書くもの: `startUpPosition`（0: Manual、1: CenterOwner（省略時）、2: CenterScreen、3: WindowsDefault）・`showModal`・`tag`（130 文字まで）・`helpContextId`・`rightToLeft`・`whatsThisButton`・`whatsThisHelp`。真偽値は VBABOOL（`0` / `-1`）で書く<br>・フォームのレコード（`f` ストリーム）に書くもの: `enabled`（`false` はデザイナブロックの `Enabled = 0` も書く）・`borderColor`・`cycle`・`mousePointer`・`specialEffect`・`zoom`（10〜400）・`drawBuffer`・`scrollBars`・`keepScrollBarsVisible`（0: None、1: Horizontal、2: Vertical、3: Both（省略時））・`scrollWidth` / `scrollHeight`（ポイント。0 はフォームの大きさ）・`scrollLeft` / `scrollTop`<br>取り込み（`ras form pull`）では、新しいフォームと違う値のものだけを書き出す。デザイナブロックに行が無いプロパティは書き出さない（`StartUpPosition` は、VBE が 0（Manual）のとき行を書かないため、行が無ければ 0 として書き出す）。`Left` / `Top`（`ClientLeft` / `ClientTop`）は、ウィンドウの枠の大きさが環境で変わるため扱わない |
| フォント | `font` を書かないコントロールには、システムの UI フォントの 10pt を書き込む。`target.codepage` が 932 なら Yu Gothic UI 10pt（`charset` 128、`pitchAndFamily` 2）、ほかは Segoe UI 10pt（`charset` 0）。VS Code のデザイナー・プレイグラウンドが作るコントロールと同じで、VBE が新しいコントロールに保存する MS UI Gothic 9pt（英語版は Tahoma 8pt）ではない（Excel 365 ではほかの文字と書体が違って見えるため）。`font` を書かないフォームと `Frame` にも同じフォントを書き込む（実行時に `Controls.Add` で置くコントロールは、置いた先のフォームやフレームのフォントになる）。フォームとフレームの `font` は書いた項目だけを書き込み、書かなかった項目は MSForms の既定になる。コントロールの `font` に書いた項目は既定のフォントを置き換え、書かなかった項目はこのまま残る（VBA から `Font.Name` だけを変えたときと同じ）。この既定では 1 行の `TextBox`・`ComboBox`・`filePicker` の高さは 18.75pt 以上が要るので、高さを書かないときは 18.75pt で作る（`filePicker` のボタンはフォントを書かなくても 9pt）。取り込みでは、この既定と同じフォント（フォーム・フレーム・コントロール）は書き出さない。`font.pitchAndFamily`（0〜255。Windows の `lfPitchAndFamily`）を書ける。0 は保存しないことを表し、取り込みでは保存されていないフォントを 0 と書き出す（デザイナーのフォントの編集には出さない）。太字・斜体・下線・取り消し線は、VBE が VBA から設定されたときと同じく効果に `CFE_AUTOCOLOR`（`0x40000000`）を付けて書き込む（無いと MSForms の文字の描き方がわずかに変わる）。また、無効（`enabled: false`）の `Label`・`TextBox`・`CommandButton`・`ComboBox`・`CheckBox`・`OptionButton`・`ToggleButton` には、Excel と同じくフォントの効果に `CFE_DISABLED` / `CFE_AUTOCOLOR`（`FontEffects` の `0x40002000`。文字を淡色で描く指定）を書き込む。xlflow はどちらも書かない |
| 画像とマウス アイコン | `picture` は `Image` のほか、`Label`・`CommandButton`・`CheckBox`・`OptionButton`・`ToggleButton`（キャプションの横の画像。位置は `picturePosition`: 0 LeftTop〜12 Center、省略時は 7 AboveCenter）、`Frame`・`Page`（背景。`pictureAlignment`・`pictureSizeMode`・`pictureTiling`）とフォーム（`form.picture`。`form.pictureAlignment` など）に書ける。`mouseIcon` は `mousePointer` を持つコントロールとフォームに書け、`mousePointer` 99（Custom）のときのポインターになる。どちらも下の「画像」と同じく `{ "path": … }` / `{ "remove": true }` で指定する。xlflow では `Image` の `picture` だけ |

**画像（`picture`）とマウス アイコン（`mouseIcon`）**

* `"picture": { "path": "forms/assets/logo.bmp" }` で画像ファイルを指定する。パスはプロジェクトのルート（`ras.toml` のあるフォルダー）からの相対パスで、ルートの外（`..`、絶対パス、ドライブ指定）は指定できない。
* 指定できる形式は BMP・JPEG・PNG・GIF・WebP・TIFF・ICO。ファイルの大きさは 16 MiB まで。形式は拡張子ではなくファイルの内容で判別する。メタファイル（WMF / EMF）は使えない。
* デザイナストレージに埋め込むのは、MS-Forms が読める形であることを xlflow が実機の Excel で確認している 2 種類だけとする: BMP（40 バイトの `BITMAPINFOHEADER`、24 ビットまたは 32 ビット、無圧縮）と JPEG。この形のファイルは内容のまま `StdPicture` として埋め込む（1,600 万ピクセルまで）。
* それ以外の画像（PNG・GIF・WebP・TIFF・ICO、および 8 ビットや RLE 圧縮・V4 / V5 ヘッダーなどの BMP）は、書き込みのたびにデコードして 24 ビットの BMP に変換してから埋め込む。元のファイルは書き換えず、`picture.path` は元のファイルを指したままでよい。
  * 透過部分は、その `Image` の `backColor` に重ねて塗りつぶす（BMP には透過が無いため）。`backColor` がシステム カラーのときは Windows の既定の色（`buttonFace` は `#F0F0F0`）、指定が無いときは `buttonFace` として扱う。
  * アニメーション GIF は最初のコマ、複数の画像を持つ ICO は最も大きいものを使う。
  * 変換後の BMP は 16 MiB まで（おおよそ 550 万ピクセル）。これを超える画像はエラーとする（小さくするか、JPEG にする）。
  * 同じファイルと同じ背景色からは、常に同じ BMP ができる（デザインのハッシュが変わらない）。
* ブックを開くのに元のファイルは要らない。
* `"picture": { "remove": true }` は画像なしを表す（`picture` を書かない場合と同じ）。
* コントロールの画像は、そのレコードの `Picture`（`MorphData` / `CommandButton` / `Label` の `StreamData`）に、`Frame`・`Page`・フォームの背景は、それぞれの `f` ストリームのフォント（`TextProps`）の後ろに書き込む。`pictureTiling` は値を持たない `FormPropMask` のビット（24）で表す。
* `mouseIcon` に指定できるのはアイコン（ICO）とカーソル（CUR）のファイルで、変換せずにそのまま `StdPicture` として埋め込む（[MS-OFORMS] 2.4.13 は `StdPicture` にアイコンを持てるとしている）。MS-Forms がそのまま持てる BMP / JPEG も受け付けるが、変換はしない。フォームと `Frame` / `Page` のものは `f` ストリームのフォントの前に書き込む。

#### 14.11.2 コードビハインド（`forms/<Name>.ras`）

フォームのイベント処理などのコードは RAS で書く。コンパイラは `forms/<Name>.ras` を `src/` のモジュールと一緒に解析し、標準モジュールではなく**フォームのコードモジュール**として出力する（`ras build` は `build/` に書き出さず、`ras pack` / `ras sync` がデザイナストレージと一緒にブックへ書き込む）。

```typescript
// forms/frmInput.ras
let count = 0;
/** OK で閉じたか（他のモジュールから `frmInput.accepted` で読み書きできる）。 */
export let accepted = false;

@on("UserForm.Initialize")
function init() {
    this.caption = `入力（${count}）`;
}

@on("btnOK.Click")
function ok() {
    if (this.txtName.text == "") {
        msgBox("名前を入力してください");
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

/** 入力された名前（他のモジュールから `frmInput.enteredName()` で呼べる）。 */
export function enteredName(): string {
    return this.txtName.text;
}
```

* **`this`:** コードビハインドの関数の中では、`this` がフォーム（VBA の `Me`）を表す。型はフォーム名の型で、`MSForms.UserForm` のメンバー（`caption`・`hide()`・`controls` など）と、`.form.json` のコントロールを持つ。コントロールは `this.<コントロール名>` で参照し、型は `MSForms.TextBox` などの組み込みコントロールの型（`ProgressBar` / `FilePicker` は同梱の同名のクラス（§14.11.13・§14.11.14）、カスタム コントロールは `object`）。フォームにないメンバーはエラー（`E0202`）。
* **型定義:** Microsoft Forms 2.0 の型（`MSForms.UserForm`・`MSForms.Control`・各コントロール・`MSForms.ReturnBoolean` などのイベント引数・`fm…` 列挙型）と `load` / `unload` / `loadPicture`、`vbModeless` / `vbFormControlMenu` などの定数を同梱する（`stdlib/msforms.d.ras`）。名前の綴りは他の型定義と同じく camelCase（§15.3.1）。生成する VBA では `MSForms.TextBox` のように名前空間付きで宣言する。
* **イベント:** `@on("<コントロール名>.<イベント>")` を付けた関数がイベントを受け取る。フォーム自身のイベントは `UserForm.<イベント>`（`Initialize`・`Activate`・`QueryClose`・`Terminate` など）。コンパイラは VBE と同じ宣言のイベント プロシージャ（`Private Sub btnOK_Click()`、`Private Sub txtName_Exit(ByVal Cancel As MSForms.ReturnBoolean)` など）をフォームのコードモジュールに生成し、そこからハンドラを呼ぶ。イベントと引数は xlflow が VBE で採取した一覧に従う（VS Code 拡張と共通）。
  * ドキュメントモジュールのイベント（§12.2）と同じく、同じイベントに複数のハンドラを書け（宣言順に呼ぶ）、ハンドラ実行中に自身が発火させたイベントは無視する（`@on("…", { reentrant: true })` で解除）。ハンドラで捕捉されなかったエラーは RAS のエラーダイアログで表示する。
  * ハンドラの引数はイベントの引数の先頭から順に受け取り、省略できる。`ByVal` のオブジェクト引数（`MSForms.ReturnBoolean` など）は `value` に代入して結果を返す。`QueryClose` の `Cancel` のような `ByRef` の数値引数を書き換えるときは、`byref cancel: short` と宣言する（イベント プロシージャの宣言と型を合わせるため `Integer` は `short`）。
  * エラー: コントロールがない（`E0613`）、そのコントロールにないイベント（`E0611`。ページのイベントは親の `MultiPage` で受け取る）、引数が多すぎる（`E0612`）、引数の型が合わない（`E0301`）、関数名が生成するイベント プロシージャ名（`btnOK_Click`）と同じ（`E0614`）。
* **変数:** トップレベルの `let` / `const` はフォームのモジュール変数（`Private`）になる。初期値は `UserForm_Initialize` の先頭で設定する（`Initialize` のハンドラが無くても生成する）。フォームのインスタンスごとに持つ。
* **インスタンスと戻り値:** `function constructor(...)` を書くと `new frmInput(...)` で引数を渡してインスタンスを作れ、`this.close(値)` の値を `showModal()` で受け取れる（§14.11.9）。
* **公開:** `export function` はフォームの `Public` メンバーになり、他のモジュールからフォームの既定のインスタンス経由で `frmInput.enteredName()` のように呼べる。フォーム名はどこからでも参照できるグローバル（既定のインスタンス）で、`frmInput.show()` のように使う。`export` しない関数は `Private`。コードビハインドの関数はマクロ入口にならない（§12.4 のラップもしない）。
* **公開の変数（`export let`）:** `export let accepted = false;` はフォームのモジュールの `Public` 変数になり、他のモジュールからフォームのメンバーとして読み書きできる（既定のインスタンスは `frmInput.accepted`、`new` で作ったインスタンスは `f.accepted`。コードビハインドの中では `accepted` でも `this.accepted` でもよい）。値はインスタンスごとに持ち、初期値はほかの変数と同じく `UserForm_Initialize` の先頭で設定する。型注釈は省略できる（初期値から推論する）。VBA の識別子として使えない名前は、標準モジュールの変数と同じく `_` を付けて出力する（`name` → `name_`）。
  * `export const` は書けない（VBA のオブジェクト モジュールは `Public Const` を持てない。`E0630`）。配列（`any[]` 以外）・構造体の変数も `export` できない（同じく公開できないため。`E0643`）。値を返す関数を `export` する。
  * コントロール・公開する関数と同じ名前（大文字小文字を区別しない）は付けられない（`E0101`）。`export` していない変数は、他のモジュールから参照できない（`E0202`）。
* **`WithEvents`:** トップレベルの変数のイベントは、`@on("<変数名>.<イベント>")` で受け取れる（§12.2.2）。
* **実行時に付けるハンドラ:** 同じ処理を多くのコントロールに付けるときは、`Initialize` のハンドラで `this.controls.on("Change", (c) => …)` / `[this.txtA, this.txtB].on("Change", …)` / `this.btnOK.on("Click", …)` のように付ける（§12.2.3）。フォームが閉じると外れる。
* **書けないもの（`E0630`・`E0632`）:** トップレベルの文、クラス・インターフェイス・構造体・`declare module`、`export` した定数・列挙型・型エイリアス、`@macro` / `@init` / `@udf` / `@ribbon`、拡張メソッド。共有したいものは `src/` のモジュールに置き、`import` して使う（コードビハインドは `import` できる。コードビハインドを `import` することはできない）。
* `.form.json` が無い `forms/<Name>.ras` はエラー（`E0631`）。
* デバッグ実行（§14.10）では、フォームを VS Code のパネルに表示してコードビハインドを動かす（§14.10.7）。Excel 本体でフォームを表示して動かすのは「Excel で実行」（§14.11.8）。

#### 14.11.3 コマンド

| コマンド | 動作 |
|---|---|
| `ras form new <Name>` | `forms/<Name>.form.json`（240×180、caption = 名前、コントロールなし）と、書き方の例をコメントで示した `forms/<Name>.ras` を作る。既にあれば何もしない |
| `ras form check` | プロジェクトをコンパイルし、すべてのフォームを検査して、ブックへの書き込みと同じ生成まで行う。エラーがあれば終了コード 1 |
| `ras form pull [<Name>…] [--book <file>] [--force]` | ブックにあるフォームを `forms/` に取り出す。コードは RAS に変換する（§14.11.6） |
| `ras check` / `ras build` | RAS ソース（コードビハインドを含む）と合わせてフォームも検査する（`ras build` はフォームを `build/` に出力しない） |
| `ras pack` | RAS 管理モジュールと合わせて、すべてのフォーム（デザイナストレージとコードモジュール）をブックに書き込む |
| `ras sync` | Excel で開いているブックへ、RAS 管理モジュールと合わせてフォームを反映する（§14.11.7） |
| `ras watch` | `forms/` の変更も監視する（ブックが開いていれば `ras sync`、閉じていれば `ras pack` と同じ書き込みを行う） |

#### 14.11.4 書き込み（`ras pack`）

1. デザイナストレージ（`<Name>/f`・`o`・`\x01CompObj`・`\x03VBFrame`、コンテナーごとの `i<ID>/` サブストレージ、`MultiPage` の `x`）を FormSpec から一から生成する。生成したフォームを読み戻して書き直すと同じデザイナストレージになること（`crates/ras-form/tests/fixtures.rs`）、全プロパティについて書いた値が読み戻せること（`crates/ras-form/src/scalars.rs` のテスト）を自動テストで確認している。実物の Excel との突き合わせには `tools/excel-check` を使う。
2. コードモジュール `VBA/<Name>` を作る。新しいフォームには `VB_Base = "0{GUID}{GUID}"`（新しい 2 つの GUID）を含むフォーム用の属性ヘッダーを付け、既存のフォームはヘッダーを保持してコードだけを置き換える。
3. コードの先頭行は目印の行 `' RAS-FORM forms/<Name>.form.json design=<ハッシュ> code=<ハッシュ>` とし、RAS が生成したフォームであることを表す。`design` はデザイナストレージ、`code` はその後ろに続くコードのハッシュ（16 進 16 桁）で、ライブ同期が変更の有無を判断するのに使う（§14.11.7）。目印の後ろにコードビハインドをコンパイルしたコードと、必要なら生成コード（§14.11.5）が続く。
4. `PROJECT` ストリームに `BaseClass=<Name>` 行を加え、Microsoft Forms 2.0 Object Library（`MSForms`）の参照が無ければ `dir` ストリームに追加する。
5. 同名のフォームが既にあれば、デザイナストレージを丸ごと置き換える。デザインもコードも変わっていなければ「変更なし」として扱う。
6. 次の場合はエラーとし、何も書き込まない: RAS モジュールと同じ名前、フォームではない同名のモジュールがある、目印の無い（VBE で作った）同名のフォームがある（`--overwrite` で置き換えを許可する）。

`ras unpack` は、目印のあるフォームを `vba/` に取り出さない。`forms/` から消したフォームは、ブックからは削除しない（VBE で削除する）。

#### 14.11.5 リストの項目（`list` / `selectedIndex`）

MS-Forms は `ComboBox` / `ListBox` の項目をデザイナストレージに保存しない（デザイン時に `AddItem` しても、ブックを保存して開き直すと消える）。そのため `list` と `selectedIndex` は、フォームの読み込み時に実行されるコードとしてコードモジュールに出力する。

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
        .AddItem "通常"
        .AddItem "お急ぎ"
        .ListIndex = 0
    End With
End Sub
'--- RAS END ---
```

* `list` の項目は文字列か、列ごとの文字列の配列（1〜10 列。`["001", "山田"]`）。複数の列を持つ項目は、`AddItem` で最初の列を、`.List(.ListCount - 1, <列>) = …` で残りの列を設定する（MSForms がセルに連動しないリストに `AddItem` / `List` で設定できるのは 10 列まで）。表示する列の数や幅は `columnCount` / `columnWidths` で指定する。
* 項目を設定するプロシージャ `RAS_FormInit` を、モジュール末尾の RAS 管理領域（`'--- RAS BEGIN ---` / `'--- RAS END ---` で囲む）に生成する。宣言部の後ろに置くので、コードビハインドの `Option Explicit` やモジュールレベルの宣言と干渉しない。
* コードビハインドに `UserForm_Initialize` が無ければ、`RAS_FormInit` を呼ぶだけの `UserForm_Initialize` も管理領域に生成する。
* コンパイルしたコードに `UserForm_Initialize`（`@on("UserForm.Initialize")` のハンドラや変数の初期化があると生成される）があれば、その先頭に `RAS_FormInit '--- RAS ---` の 1 行を挿入する。
* `selectedIndex` は `-1`（選択なし）か、`list` の範囲内の番号。`list` が無いコントロールでは `-1` 以外を指定できない（`UFV020`）。
* `rowSource` を指定したコントロールには `list` を書けない（`UFV021`）。MSForms はセル範囲から項目を読むリストへの `AddItem` を拒むため。
* 項目の文字列のうち、制御文字とコードページで表せない文字は `ChrW(n)` で出力する。
* コードビハインドでは `RAS_FormInit` という名前のプロシージャと、管理領域の目印の行を書けない（エラー）。

#### 14.11.6 取り出し（`ras form pull`）

ブック（保存されているファイル）のフォームを読み、`forms/<Name>.form.json`・`forms/<Name>.ras` と画像ファイルを書き出す。Excel は使わない。VBE で作ったフォームを `forms/` の管理に移すとき、VBE でデザインを直したフォームを取り込み直すときに使う。

* 名前を省略するとブックのすべてのフォームが対象。`forms/` に同名のファイルが既にあるフォームは書き出さない（`--force` で置き換える）。
* **デザイン:** デザイナストレージを読み、FormSpec にする（xlflow の projection を移植し、生成側が書けるプロパティを取り込むよう広げたもの）。`Tag` / `ControlTipText`（`tag` / `controlTipText`）、`GroupName`・`MaxLength`・`BorderColor`（`properties`）も取り込む。Excel が保存したフォーム（`crates/ras-form/tests/data`）の読み取り結果は `crates/ras-form/tests/snapshot.rs` で確認している。キャプションが保存されていないコントロールは `caption: ""` とし、フォームのキャプションがフォームのレコードに無ければデザイナブロック（`VBFrame`）の `Caption` を使う。
* **画像:** コントロールとフォームの画像（BMP / JPEG として保存されているもの）を `forms/assets/<Name>.<コントロール名>.bmp|jpg`（フォームのものは `forms/assets/<Name>.bmp|jpg`）に書き出し、`picture.path` で参照する。マウス アイコンは `forms/assets/<Name>[.<コントロール名>].mouseIcon.ico|cur` に書き出し、`mouseIcon.path` で参照する。Excel は JPEG を読み込んだ画像も BMP で保存するため、取り出した画像は多くの場合 BMP になる。書き込み時に変換された画像（PNG など）も、取り出すと変換後の BMP になる。
* **コード:** コードモジュールから `Attribute` 行を除いた VBA を RAS に変換して `forms/<Name>.ras` に書く（下記）。RAS が書き込んだフォームの場合は、目印の行・RAS 管理領域・挿入した `RAS_FormInit` の呼び出しも除いてから変換する。
  * RAS が書き込んだフォーム（目印の行がある）で、`forms/<Name>.ras` が既にあるときは、コードビハインドを書き換えない（そのファイルからコンパイルしたコードなので）。デザインだけを取り込み直す。VBE でコードを編集しても取り込まれない。
* **VBA から RAS への変換:** 構文を読み替えて RAS を書く（`ras_compiler::vba2ras`）。
  * イベント プロシージャ `<コントロール>_<イベント>` は `@on("<コントロール>.<イベント>")` を付けた関数（名前は `btnOKClick` のように付ける）に、`Me` は `this` に、コントロールの参照は `this.<コントロール名>` にする。既定メンバーで使われているコントロール（`txtName = "x"`、`If chkAll Then`）と `MSForms.ReturnBoolean` などの引数（`Cancel = True`）は `.value` を補う。
  * ホストの関数・メンバーは RAS の綴り（`MsgBox` → `msgBox`、`.ListIndex` → `.listIndex`）、型は RAS の型（`Long` → `int`、`Integer` → `int`（イベントの引数は `short`）、`Range` → `Excel.Range`、`TextBox` → `MSForms.TextBox`）にする。
  * `&` の連結はテンプレートリテラル、`/` は実数の除算（整数同士なら `as double` を補う）、`=` / `<>` は `==` / `!=`、`And` / `Or` / `Not` は `&&` / `||` / `!`（数値の演算は `&` / `|` / `~`）にする。
  * `If` / `Select Case`（`if` の連鎖にする）/ `For` / `For Each` / `Do … Loop` / `While … Wend` / `With`（対象を繰り返し書くか、一時的な `const` に入れる）/ `Exit` を変換する。`On Error Resume Next` … `On Error GoTo 0` は `try { … } catch { resume; }`、`On Error GoTo <ラベル>` … `Exit Sub` / `<ラベル>:` … は `try { … } catch (e) { … }`（ハンドラ内の `Err.Number` / `Err.Description` は `e.code` / `e.description`）にする。ハンドラが `Resume <ラベル>` で後始末に戻る形（`Done:` … `Exit Sub` / `<ラベル>:` … `Resume Done`）は、`Done:` からを `try` の後ろに置く（後始末の中のエラーはハンドラへ行かなくなる）。`Exit Sub` が無くエラーが無くてもラベルの後ろへ進む形は、`try { … } catch (e) { }` の後ろにその文を置く。ハンドラが `Resume Next` だけなら `try { … } catch { resume; }` にする。`Do While a … Loop Until b` のように両側に条件のある繰り返しは、`while (a) { … if (b) { break; } }` にする。
  * `Function` の戻り値（`関数名 = 値`）は `return` かローカル変数 `result` にする。引数は `ByVal` が既定になるため、`ByVal` の無い引数はプロシージャ内で代入している場合だけ `byref` にする。
  * RAS が書き込んだフォームのコード（`.ras` の無いプロジェクトへ取り出したとき）は、生成したイベント プロシージャを `@on` に、変数の初期化（`RAS_ModInit`）を変数の初期値に戻す。行番号（`Erl` 用）は捨てる。
  * `Property` はアクセサー（`get` / `set`。§3.6）、`ParamArray` は可変長引数（§3.5）、`Like` は `like(…)`、`Null` は `dbNull`、`Empty` は `null`、`Static` 変数はプロシージャ名を付けたファイルの変数、`Public` 変数は `export let` にする。配列は宣言した下限のまま扱うため `any` にする（`Dim a()` → `dynamicArray()`、`ReDim` → `redim` / `redimPreserve`、`a(i, j)` → `a[i, j]`、`Erase` → `erase`。§4.6）。引数を取るプロパティへの代入（`lst.Selected(i) = True`）はそのまま書く（§3.6.3）。`Cells(…) = x` のように `Range` に代入しているものは `.value` を補う。`Set` を付けない代入の右辺がオブジェクトかもしれないときは `letValue(…)` で包む（§14.7.4）。
  * `GoTo` は、飛び先のラベルと同じ文の並びの中（その中のブロックの中からを含む）にあれば、ブロックにする。後ろのラベルへ飛ぶもの（`GoTo Finally` … `Finally:`）は、最初の `GoTo` からラベルまでをラベル付きの `toFinally: do { … } while (false);` にし、`GoTo` を `break toFinally;` にする。前のラベルへ飛ぶもの（`Again:` … `GoTo Again`）は、ラベルから最後の `GoTo` までを `againAgain: while (true) { … break; }` にし、`GoTo` を `continue againAgain;` にする。繰り返しの本体の最後のラベルへ飛ぶもの（`GoTo NextRow` … `NextRow:` / `Next`）は `continue;` にする。こうしてできたブロックや別の種類の繰り返しをまたぐ `Exit For` / `Exit Do` は、その繰り返しにラベル（`loop1:`）を付けて `break loop1;` にする。ブロックの中へ飛ぶ `GoTo`、範囲が互いに食い違う `GoTo`、`GoSub` / `Return`、`On … GoTo`、`Resume` / `Resume Next`、上の形に当てはまらない `On Error` は変換できない（§14.10.12 の実行では状態機械にする）。
  * `Debug.Print a; b` は 1 つの文字列につなぎ（`;` はそのまま、`,` はタブ、`Spc(n)` は空白 n 個、`Tab(n)` はタブ。数値の前後に VBA が入れる空白は入らない。§14.10.12 の実行では VBA と同じ書式にする）、日付リテラルは `dateSerial(…)` / `timeSerial(…)`（`#1/2/2024#` は月/日/年）、`Stop` は `debugger;`、`TypeOf x Is T` は `x instanceof T`、`x!Name` は `x["Name"]`、`LSet s = x` / `RSet s = x` は `left` / `right` と `space` の式（ユーザー定義型どうしの `LSet` は対象外）にする。`Option Base 1` のモジュールでは、下限を書かない配列の宣言と `ReDim` の下限、標準モジュールの `Array(…)` の結果を 1 始まりにする（`Array(…)` はファイルに足した関数 `arrayBase1(…)` にする）。標準モジュールの大きさを指定した配列の変数（`Private a(1 To 8) As String`）は、添字の範囲を決める関数を初期値にする（`let a: string[] = a_init();`）。`Mid(s, i, n) = x` は `left` / `mid` の式にする。ブロックの中の `Dim` は、プロシージャの先頭での宣言にする（VBA の変数はプロシージャ全体で有効なため）。プロシージャの中の `Attribute Foo.VB_Description = …` の行（コード ペインに表示されないプロシージャの属性）は読み飛ばす。
  * 変換できないもの（ブロックの中へ飛ぶ `GoTo`、`GoSub`、`End`、`Option Compare Text`、シート・フォームのユーザー定義型、`Declare`、条件付きコンパイル、自作のイベントなど）は、元の行を `// TODO(VBA): <理由>` のコメントとして残し、コマンドの出力に警告（ファイルと行）として表示する。変換結果は必ずしもそのままコンパイルできるとは限らない。`ras check` で確認して直す。同期での取り込み（§14.7.1）では、こうしたものは VBA のまま `vba` ブロックに取り込み、型に基づく書き換えも行う（§14.7.4）。
* **リストの項目:** ブックには保存されていないので取り出せない。`--force` で既存の `.form.json` を置き換えるときは、同名の `ComboBox` / `ListBox` の `list` / `selectedIndex` と、画像の `picture.path` を既存のファイルから引き継ぐ（そのパスのファイルを書き込み時と同じ規則で変換した結果が、ブックの画像と一致する場合。PNG などを指定していたフォームは、取り込み直しても PNG を指したままになる）。
* **取り込めないもの:** FormSpec で表せないプロパティ（`helpContextId`、`accelerator`、`Frame` の `scrollBars` など）は、コントロールごとに `unsupported` に名前を記録し、コマンドの出力に警告として表示する。フォントの内容（`textProps`）は、書き戻して同じになるもの（`font` の各項目、VBE が保存する `pitchAndFamily`、太字などに付く `CFE_AUTOCOLOR`、無効のコントロールの淡色の指定、`CommandButton` の中央揃え）だけなら報告しない。これらは `forms/` から書き戻すと既定値になる。組み込み以外のコントロール（ActiveX）は `type: "Control"` として記録され、生成できない。BMP / JPEG / アイコン以外の画像（メタファイルなど）は取り出せず、`unsupported` に `picture`（`mouseIcon`）が残る（この場合は置き換える画像か `{ "remove": true }` を書くまで生成できない）。
* 取り出しただけではブックは変わらない。VBE で作ったフォームを `forms/` の内容で置き換えるには、`ras pack --overwrite`（または `ras sync --overwrite`）を実行する。
* `forms/` に無いフォームは、同期（`ras sync`・`ras pack` など）のときにも同じ変換で取り込まれ、置き換えられる（§14.7.1）。

#### 14.11.7 ライブ同期（`ras sync`、`ras watch`、VS Code の言語サーバー）

ブックが Excel で開かれているときは、§14.6 のモジュールと同じ同期の中でフォームも反映する（Windows のみ）。

| 状態 | 動作 |
|---|---|
| ブックにフォームが無い | 取り込む（作成） |
| 目印の行が同じ | 何もしない |
| `design` が同じで `code` が違う | `CodeModule` のコードだけを書き換える |
| `design` が違う | フォームを取り込み直す（更新） |
| 目印の無い同名のフォーム（VBE で作ったもの） | エラー。上書きを指定した場合は取り込み直す。同期で取り込んだフォーム（§14.7.1）は取り込み直す |

* **取り込み:** フォームを `.frm`（デザイナブロック・属性・コード）と `.frx`（24 バイトのヘッダーと、デザイナストレージを収めた複合ファイル）として一時フォルダーに書き出し、`VBComponents.Import` で読み込ませる。`.frx` の内容は `ras pack` が書くデザイナストレージと同じもの。
* **取り込み直し:** 既存のフォームを一時的な名前（`RasOld1` など）に変えてから新しいフォームを取り込み、同期全体が成功した後で古いフォームを削除する。途中で失敗した場合は、新しいフォームを削除して古いフォームの名前を戻す（§14.6 の一括性）。
* **読み込まれているフォーム:** 取り込み直すフォームとコードを書き換えるフォームは、書き込む前に閉じる。VBE で開いているデザイナーウィンドウを閉じ、読み込まれているインスタンス（`Hide` で隠しただけのフォーム、モードレスで表示中のフォーム）を `Unload` する（VBE は読み込まれているフォームの名前を変更できないため）。`Unload` はプロジェクトに一時的な標準モジュール（`RAS_SyncUnload`）を加えて `Application.Run` で実行し、終わったら削除する。フォームの `QueryClose` / `Terminate` のハンドラは実行される。`QueryClose` で閉じるのを取り消されたフォームがあれば、何も書き込まずにエラーにする。
* **変更の判断:** VBE はコードを整形して保持するため、保持されているコードと書き込んだコードは比較できない。目印の行に記録したハッシュで判断する。
* VBE でフォームのデザインやコードを直接編集しても目印の行は変わらないため、その編集は次に `forms/` 側が変わるまで残る（ドリフト検出は行わない）。VBE でのデザインの編集を残したい場合は、ブックを保存してから `ras form pull --force` で `forms/` に取り込む（コードの編集は取り込まれない。§14.11.6）。
* マクロの実行中・中断モード中は書き込まない（§14.6）。フォームを取り込み直すと、そのフォームのインスタンスとプロジェクトの状態はリセットされる。

#### 14.11.8 Excel での実行

VS Code の「Excel で実行」（フォームのコードビハインドの先頭の CodeLens、デザイナーのタイトルバーのボタン、コマンド「フォームを Excel で実行」。Windows のみ）は、ブックへ同期（§14.11.7）してから、Excel 本体でフォームを表示する。

* `Application.Run` はフォームのコードモジュールのプロシージャを呼べず、`VBA.UserForms` はプロジェクト内のコードからしか使えない。そのため、プロジェクトにフォームがあるときは、ランタイム（`RAS_Runtime`）に次のプロシージャを出力し、`Application.Run "'<ブック名>'!RAS_Runtime.RAS_ShowForm", "<フォーム名>"` で呼ぶ。

  ```vb
  Public Sub RAS_ShowForm(ByVal name As String)
      VBA.UserForms.Add(name).Show
  End Sub
  ```

* 表示の前に Excel を前面に出す（Windows が前面の切り替えを許可しない場合は、タスク バーのボタンが点滅する）。
* モーダルのフォームは閉じられるまで呼び出しが戻らない。その間、同期（保存のたびの同期を含む）は待たされる。

#### 14.11.9 インスタンスの作成と戻り値（`new` / `showModal` / `close`）

VBA のフォームには、作るときに値を渡す方法（コンストラクタの引数）と、モーダルで表示して閉じたときに値を受け取る方法がない。そのため既定のインスタンスとモジュール変数を介して受け渡すことになり、`×` ボタンで閉じられるとフォームがアンロードされて値が消える、前回の状態が既定のインスタンスに残る、といった問題が起こりやすい。RAS では、フォームのインスタンスを `new` で作り、`constructor` に引数を渡し、`showModal()` で表示して `this.close(値)` の値を受け取れる。

```typescript
// forms/frmInput.ras
function constructor(name: string, limit: int = 20) {
    this.txtName.text = name;
    this.txtName.maxLength = limit;
}

@on("btnOK.Click")
function ok() {
    this.close(this.txtName.text);       // showModal() がこの値を返す
}

@on("btnCancel.Click")
function cancel() {
    this.close();                        // 値なし: showModal() は型の既定値（""）を返す
}

// src/main.ras
export function ask() {
    const name = new frmInput("山田", 10).showModal();   // name: string
    if (name == "") return;                               // キャンセル・× ボタン
    msgBox(`こんにちは、${name} さん`);
}
```

* **`new フォーム名(引数)`:** フォームの新しいインスタンスを作る。モジュール変数の初期化と `Initialize` のハンドラの後に、コードビハインドの `function constructor(...)` を引数で呼ぶ。`constructor` は `export` せず、型パラメーターと戻り値の型を付けずに書く（`E0633`）。引数の省略値・名前付き引数は通常の関数と同じ。`constructor` が無いフォームは引数なしで `new フォーム名()` と書く（引数を渡すと `E0402`）。インスタンスはそれぞれモジュール変数を持つ（既定のインスタンスとも別）。
* **フォームの型:** フォーム名は既定のインスタンスであると同時に型名でもあり、`const f: frmInput = new frmInput("x");`、`function edit(f: frmInput)` のように書ける。
* **`showModal()`:** フォームをモーダルで表示し、閉じられるまで待って、`this.close(値)` に渡された値を返す。戻ったときにはフォームはアンロードされている（`Terminate` が起きる）。`close` 以外で閉じられた（タイトル バーの `×`、値なしの `this.close()`）ときは、戻り値の型の既定値（`""`・`0`・`false`・`null` など）を返す。既定のインスタンスにも使える（`frmInput.showModal()`）。
* **戻り値の型:** コードビハインドのすべての `this.close(値)` の値の型から決まる（関数の戻り値の推論と同じく、型が違えば `E0302`。`as` で揃える）。値を渡す `close` が無ければ `void`。構造体は渡せない（`E0636`）。同じフォームのコードビハインドの中からその `showModal()` の戻り値を使うことはできない（`E0634`）。
* **`this.close(値?)`:** コードビハインドの中でだけ書ける（`E0635`）。`showModal()` で表示したフォームは非表示にして `showModal()` に戻り、それ以外のフォーム（`show()` で表示したもの）はアンロードする（`unload(this)` と同じ）。
* **`unload(this)`:** `showModal()` / `this.close()` を使うフォームのコードビハインドで `unload(this)` と書くと警告（`W0631`）。アンロードしたフォームのモジュール変数を参照すると VBA がフォームを読み込み直す（`Initialize` が起きる）ため、`showModal()` の戻り値を保証できない。`this.close(値)` / `this.close()` で閉じる。
* **`×` ボタン:** `showModal()` で表示したフォームは、`QueryClose` のハンドラが取り消さなければ、`×` ボタンでアンロードせずに非表示にして `showModal()` に戻る（アンロードされたフォームのメンバーを参照すると VBA がフォームを読み込み直すため）。
* **生成する VBA:** `showModal()` / `close` を使うフォームのコードモジュールに次を生成する。`new` は、生成モジュール `RAS_Glue` の工場関数 `New_<フォーム名>` になる（`constructor` は `Friend Sub RAS_Construct` として出力する）。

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
      ...（QueryClose のハンドラ）
      If RAS_Modal And Cancel = 0 And CloseMode = vbFormControlMenu Then Cancel = 1: Me.Hide
  End Sub

  ' RAS_Glue
  Public Function New_frmInput(ByVal name_ As String, ByVal limit As Long) As frmInput
      Set New_frmInput = New frmInput
      New_frmInput.RAS_Construct name_, limit
  End Function

  ' 呼び出し側
  name_ = RAS_Glue.New_frmInput("山田", 10&).RAS_ShowModal()
  ```

* `ras form pull` で RAS が書き込んだフォームのコードを変換するときは、これらを `function constructor` と `this.close(...)` に戻す。
* デバッグ実行（§14.10.7）でも同じように動く。

#### 14.11.10 表示スケール（DPI）

Windows の表示スケールが 100% 以外（125%・150% など）のとき、VBA はデザインの大きさからフォームのウィンドウを作るが、タイトル バーと枠の大きさはポイントの比率どおりには拡大されないため、フォームの内側がデザインより小さく（大きく）なり、右端・下端のコントロールが欠けたり余白が出たりする。RAS が書き込むフォームは、フォームの読み込み時（`UserForm_Initialize` の先頭で呼ぶ `RAS_FormInit`。§14.11.5）に、内側の大きさ（`InsideWidth` / `InsideHeight`）を `form.width` / `form.height` に合わせる。

```vb
Private Sub RAS_FormInit()
    If Abs(Me.InsideWidth - 240) >= 1 Then Me.Width = Me.Width + 240 - Me.InsideWidth
    If Abs(Me.InsideHeight - 180) >= 1 Then Me.Height = Me.Height + 180 - Me.InsideHeight
    ...（list の項目）
End Sub
```

* 表示の拡大そのもの（文字やコントロールが表示スケールに合わせて大きくなること）は変えない。
* 1 ポイント未満の差（ピクセルの丸め）は直さない。100% の表示では何もしない。
* 値は書き込むときと同じく 96 DPI のピクセルに丸めた大きさ（§14.11.1。340pt は 339.75pt）。
* コードビハインドの `Initialize` のハンドラで `this.width` などを変えた場合は、そちらが優先される（`RAS_FormInit` はハンドラより先に動く）。

#### 14.11.11 制限

* カスタム ActiveX コントロールは生成できない（エラーになる）。
* VBE でフォームのデザインやコードを編集しても `forms/` には自動では反映されない。デザインは `ras form pull --force` で取り込める。取り込まない限り、次に `forms/` 側を変更して書き込んだ時点で `forms/` の内容に置き換わる（ドリフト検出は行わない）。
* コードビハインドの `@on("<コントロール名>.<イベント>")` で扱えるのは、組み込みのコントロールのイベントだけである。同じハンドラを複数のコントロールに付けるとき（コントロールの配列）は、`on` で付ける（§12.2.3）。
* ライブ同期でのフォームの取り込み（`VBComponents.Import`）は、Excel の無い環境では自動テストできない。`.frx` の構成は Excel が書き出したファイルと照合している（`crates/ras-form/tests/project.rs`）。

#### 14.11.12 入力のバリデーション（`validation`）

フォームの入力を、zod 風に組み立てた規則で検証し、エラーを各コントロールの下のラベルに表示する。現代的な Web の入力フォームと同じく、コントロールで入力を確定した（フォーカスが離れた）時点で検証し、一度確定したコントロールはその後の入力のたびに検証し直す（直すとすぐにエラーが消える）。ライブラリは RAS で書かれた同梱のモジュール `validation`（`crates/ras-compiler/stdlib/validation.ras`）で、使ったときだけ出力する。

```typescript
// forms/frmOrder.ras
import * as z from "validation";

const form = new z.FormValidator();       // モジュール変数に置くと、コントロールのイベントがつながる

function constructor() {
    form.rule(this.txtName, z.string().required("名前を入力してください").max(20));
    form.rule(this.txtAge, z.int().min(0).max(150));
    form.rule(this.txtMail, z.string().email());
    form.rule(this.chkAgree, z.boolean().required("同意が必要です"));
}

// 前の入力によって規則を変える: いつでも rule / remove を呼び直せる
@on("cboKind.Change")
function kindChanged() {
    if (this.cboKind.text == "法人") {
        form.rule(this.txtCorp, z.string().required("法人名を入力してください"));
    } else {
        form.remove(this.txtCorp);
    }
}

@on("btnOK.Click")
function ok() {
    if (!form.validateAll()) return;      // すべて検証してエラーを表示し、最初のエラーへフォーカスを移す
    this.close(this.txtName.text);
}
```

* **スキーマ（`ValidationSchema`）:** `z.string()` / `z.int()` / `z.number()` / `z.date()` / `z.boolean()` で作り、規則のメソッドをつなげる（どれも同じスキーマを返す）。`int` / `number` / `date` に渡すメッセージは、型に合わない入力（`"abc"`）のエラーになる。

  | メソッド | 規則 | 既定のメッセージ |
  |---|---|---|
  | `required(msg?)` | 空欄（空白だけを含む）でない。`boolean` ではチェックされている | 入力してください / チェックしてください |
  | `optional()` | `required()` を取り消す | |
  | `min(n, msg?)` / `max(n, msg?)` | `string` は文字数、`int` / `number` は値、`date` は日付（シリアル値。`cDbl(dateSerial(…))`）が `n` 以上 / 以下 | `n` 文字以上で… / `n` 以上で… |
  | `length(n, msg?)` | 文字数がちょうど `n` | `n` 文字で入力してください |
  | `positive(msg?)` / `nonnegative(msg?)` | 0 より大きい / 0 以上 | |
  | `regex(pattern, msg?)` | 正規表現（`VBScript.RegExp` の構文）に一致する | 形式が正しくありません |
  | `email(msg?)` | メールアドレスの形式 | メールアドレスの形式で入力してください |
  | `oneOf(values, msg?)` | `values`（`string[]`）のどれか | 一覧から選択してください |
  | `refine(fn, msg)` | `fn(値)` が `true`。ほかのコントロールの値（`this.txtA.text`）も参照できる | |
  | `noTrim()` | 前後の空白を取り除かずに検証する（既定では取り除く） | |
  | `check(value)` | 文字列を検証し、エラーのメッセージ（無ければ `""`）を返す（フォームの外でも使える） | |

  * 値はコントロールの文字列で検証する。`TextBox` / `ComboBox` / `ListBox` は `text`、`CheckBox` / `OptionButton` / `ToggleButton` はチェックされていれば `"true"`（`Null` は `""`）。
  * 空欄のときは `required()` 以外の規則を調べない（必須でない欄は空のままでよい）。規則は書いた順に調べ、最初に通らなかったもののメッセージを表示する。

* **`FormValidator`:**

  | メンバー | 動作 |
  |---|---|
  | `rule(control, schema, errorLabel?)` | コントロールに規則を付ける（既にあれば置き換える）。確定済みのコントロールは、新しい規則ですぐに表示し直す |
  | `remove(control)` | 規則を外し、表示しているエラーを消す |
  | `has(control)` | 規則があるか |
  | `validate(control)` | 1 つを検証して表示し、正しければ `true` |
  | `validateAll(focus = true)` | 規則のあるすべてを検証して表示し、すべて正しければ `true`。`focus` なら最初（規則を付けた順）のエラーのコントロールにフォーカスを移す。非表示・無効（`enabled == false`）のコントロールは検証せず、エラーを消す |
  | `isValid()` | 表示を変えずに、すべて正しいかを返す |
  | `error(control)` | 表示しているエラー（無ければ `""`） |
  | `setError(control, msg)` | エラーを直接表示する（`""` で消す）。規則で書けない検査の結果に使う |
  | `reset()` | すべてのエラーを消し、未確定に戻す（規則は残す） |
  | `errorColor` | 作るラベルの文字色（既定 `0x0000CC`、赤） |
  | `commit(control)` / `edit(control)` / `commitActive(container)` | コンパイラが生成するイベント プロシージャから呼ばれる（下記） |

* **エラーを表示するラベル:** `rule` の 3 番目の引数 `errorLabel` に自分で用意したラベルを渡すと、そこに表示する（`form.rule(this.txtTel, z.string().regex("^[0-9-]+$"), errorLabel: this.lblTelMessage)`。名前付き引数（§3.3）で書ける）。渡したラベルは位置・色・フォントをそのまま使い、`caption` と `visible` だけを変える。`rule` を呼び直すときに別のラベルを渡すと、それまでのラベルのエラーを消して新しいラベルに表示し直す。省略して呼び直すと、それまでのラベルを使い続ける。
  `errorLabel` を省略すると、コントロールと同じコンテナー（フォーム・`Frame`・`Page`）の `<コントロール名>Error`（`txtName` なら `txtNameError`）を使う。デザインに置いたラベルは、位置・色・フォントをそのまま使い、`caption` と `visible` だけを変える。無ければ最初にエラーを表示するときに `controls.add("Forms.Label.1", "<コントロール名>Error")` で作る: コントロールの直下（`top` = コントロールの下端 + 1pt、`left` / `width` はコントロールと同じ、高さはフォントの 1.5 倍 + 2pt）、背景は透明（`fmBackStyleTransparent`）、文字色は `errorColor`、フォントはコントロールと同じ。作ったラベルの分の隙間は、デザインで空けておく。エラーが無いときラベルは非表示にする。
* **イベントとのつなぎ:** フォームのコードビハインドのモジュール変数の型が `FormValidator` のとき、コンパイラはフォームのコントロールに次のイベント プロシージャを生成する（`@on` のハンドラがあれば、その後に呼ぶ）。`MSForms` のコントロールの `Exit` は `WithEvents` では受け取れない（§12.2.3）ため、コンパイラが生成する。変数が `null` の間は何もしない。

  | コントロール | イベント | 呼ぶもの |
  |---|---|---|
  | `TextBox` / `ComboBox` / `ListBox` / `CheckBox` / `OptionButton` / `ToggleButton` | `Exit`（入力の確定） | `commit`: 確定済みにして検証する |
  | 同上 | `Change` | `edit`: 確定済みのコントロールを検証し直す。`CheckBox` / `OptionButton` / `ToggleButton` / `ListBox` は変更がそのまま確定になる |
  | `Frame` / `MultiPage` | `Exit` | `commitActive`: 中でフォーカスを持っていたコントロールを確定する（MSForms は、フォーカスがフレームの外へ出るとき中のコントロールの `Exit` を起こさないため） |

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

* **規則を付ける時期:** 通常は `constructor`（または `Initialize` のハンドラ）で付ける。前の入力によって規則が変わるときは、そのコントロールの `Change` などのハンドラで `rule` / `remove` を呼ぶ。`refine` の関数の中でほかのコントロールの値を読めば、確定のたびにその時点の値で検証される。
* **生成する VBA:** 標準モジュール `RAS_Validation`（`z.string()` などのスキーマを作る関数）と、クラス モジュール `FormValidator`・`ValidationSchema`・`RAS_ValidationField`・`RAS_ValidationCheck` を出力する。`refine` の関数はエスケープするアロー関数（§4.3）になる。
* **デバッグ実行:** フォームのデバッグ実行（§14.10.7）でも同じく動く。ランタイムは `Controls.Add`（`"Forms.<種類>.1"`）と、それで足したコントロールの `Controls.Remove` に対応し、パネルに足したコントロールを描く。
* `FormValidator` を `src/` のモジュールの変数に置いてもイベントはつながらない（その場合は `commit` などを自分で呼ぶ）。
* `×` ボタンで閉じるとき、`Exit` は起きない（検証しない）。

#### 14.11.13 プログレスバー（`ProgressBar`）

ラベル・割合・バーを組み合わせたプログレスバーを、組み込みのコントロールと同じようにデザインに置き、プロパティで操作する。MSForms にはプログレスバーが無い（Windows コモン コントロールのものは、すべての PC にあるとは限らない ActiveX コントロール）ので、RAS が MSForms のラベルを組み合わせて作る。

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
    this.pbUpload.caption = "アップロード中";
    for (let i = 0; i < files.length; i++) {
        upload(files[i]);
        this.pbUpload.value = (i + 1) * 100 / files.length;
    }
}

// ほかのモジュールからも、コントロールと同じく参照できる
frmUpload.pbUpload.value = 0;
```

* **デザインのプロパティ:** 共通のプロパティ（`left` / `top` / `width` / `height` / `enabled` / `visible` / `tag` / `controlTipText`。`tabIndex` は無い）と次のもの。既定の大きさは 200×24 ポイント。

  | プロパティ | 内容 | 省略時 |
  |---|---|---|
  | `caption` | 左上に表示する文字列 | `""` |
  | `value` | 現在の値（`min` 以上 `max` 以下） | 0 |
  | `min` / `max` | 値の範囲（`max` は `min` より大きい） | 0 / 100 |
  | `showValue` | 割合（`56%`）を右上に表示する | `true` |
  | `barHeight` | バーの太さ（ポイント） | 4.5（6 ピクセル） |
  | `barColor` | バーの色 | システム カラー `highlight`（下記） |
  | `trackColor` | バーの下地の色 | `#D7D7D7`（下記） |
  | `foreColor` / `font` | `caption` の文字色とフォント（`font` は割合にも使う） | ラベルの既定 |
  | `valueColor` | 割合の文字色 | `grayText` |

  検査結果のコードは `UFV024`（`max` が `min` 以下、`value` が範囲の外、`barHeight` が 0.75〜1000 の外、色の指定が不正、下記のラベルの名前がほかのコントロールと同じ）。

* **書き込み:** `ras pack` / `ras sync` は、プログレスバーを同じ位置に重ねた 4 つのラベルとして書き込む。

  | ラベル | 位置 | 内容 |
  |---|---|---|
  | `<名前>_Track` | 下端。高さ `barHeight`、幅は全体 | 下地（`trackColor`）。`Tag` に、ラベルでは表せない設定（`RAS.ProgressBar\|min=0\|max=100\|value=56\|showValue=1`）を持つ |
  | `<名前>_Bar` | `_Track` と同じ。幅は割合（ピクセルに丸める） | バー（`barColor`）。値が `min` 以下のときは非表示 |
  | `<名前>_Caption` | 上端。高さは全体からバーと間隔 3pt を引いたもの、幅は割合の 36pt を除いたもの | `caption`（背景は透明） |
  | `<名前>_Value` | 右上。幅 36pt | 割合（右揃え、背景は透明。`showValue` が `false` なら非表示） |

  ラベルの名前は `<名前>_Track` などで固定なので、フォームにこれらの名前のコントロールを置けない（`UFV024`）。`ras form pull` は、`_Track` の `Tag` が `RAS.ProgressBar` で始まる 4 つのラベルを、プログレスバーに戻して取り込む。

* **コードからの操作:** フォームの `this.<名前>`（ほかのモジュールからは `frmUpload.<名前>`）は、同梱のクラス `ProgressBar`（`crates/ras-compiler/stdlib/progressbar.ras`。RAS で書いたもの）のオブジェクトである。

  | メンバー | 内容 |
  |---|---|
  | `value` / `min` / `max` | 値と範囲（`double`）。範囲の外の値も設定でき、バーは端で止まる |
  | `fraction` / `text` | 進み具合（0〜1。読み取り専用）と、右上に表示する文字列（`"56%"`。四捨五入） |
  | `caption` / `showValue` | 左上の文字列、割合を表示するか |
  | `barColor` / `trackColor` / `foreColor` / `valueColor` | 色（VBA の色の値。`rgb(0, 120, 215)` など） |
  | `barHeight` | バーの太さ（ポイント） |
  | `left` / `top` / `width` / `height` | 位置と大きさ（ポイント）。変えるとラベルを並べ直す |
  | `visible` / `enabled` / `tag` / `controlTipText` | コントロールと同じ（`tag` は `_Caption` の `Tag`） |

  イベントは無い（`@on("pbUpload.Click")` はエラー）。

* **生成する VBA:** フォームのコードモジュールに `Public pbUpload As ProgressBar` を宣言し、`UserForm_Initialize` の先頭（`RAS_FormInit` の後、コードビハインドのハンドラより前）でラベルにつなぐ。コードビハインドが無いフォームにも、このためのコードモジュールを出力する。クラス モジュール `ProgressBar` と標準モジュール `RAS_ProgressBar` は、プログレスバーを置いたときだけ出力する。手書きの VBA からも `frmUpload.pbUpload.Value = 56` のように使える。

  ```vb
  Public pbUpload As ProgressBar

  Private Sub UserForm_Initialize()
      RAS_FormInit '--- RAS ---
      On Error GoTo RAS_OnError
      Set pbUpload = New ProgressBar
      pbUpload.RAS_Attach Me, "pbUpload"
      …
  ```

* **既定の色:** `barColor` を省略すると、システム カラー `highlight`（`vbHighlight`。選択した項目の背景の色で、Windows 10 / 11 では `#0078D7`）で書き込む。デザイナーは `#0078D7` で描く。`trackColor` の既定の `#D7D7D7` は、フォームの既定の背景（`buttonFace`、`#F0F0F0`）とのコントラスト比が、白地に `#E5E5E5` を置いたときと同じ（約 1.26）になる灰色。それより前に書き込んだブックの `Tag` の `accent=` は無視する。
* **デバッグ実行:** フォームのパネル（§14.10.7）では、書き込みと同じ 4 つのラベルとして描き、同じクラスで操作する。
* **デザイナー:** ツールボックスの「標準」に `ProgressBar` がある。キャンバスには書き込むのと同じ配置で描き、ほかのコントロールと同じく移動・サイズ変更でき、プロパティ グリッドで上の表のプロパティを編集できる。

#### 14.11.14 ファイル・フォルダーの選択欄（`FilePicker`）

パスを入れるテキスト ボックスと、その右にくっつけたボタンの組。ボタンを押すと `Application.FileDialog` を表示し、選んだパスを欄に入れる。欄には直接入力・貼り付けもできる。ダイアログのプロパティは `FileDialog` と同じ名前・値で、デザインにもコードにも書ける。

```
[C:\Users\me\Documents\report.xlsx            ][...]
```

```json
{ "id": "fp", "name": "fpBook", "type": "FilePicker", "left": 12, "top": 12, "width": 240,
  "title": "ブックを選択", "filters": [{ "description": "Excel ブック", "extensions": "*.xlsx; *.xlsm" }] }
```

```typescript
// forms/frmImport.ras
@on("fpBook.Change")                       // 欄のイベント（入力・貼り付け・ボタンで選んだとき）
function changed() {
    this.btnOK.enabled = this.fpBook.path != "";
}

@on("btnOK.Click")
function ok() {
    this.close(this.fpBook.path);           // 欄の（最初の）パス
}

// コードからダイアログを出す: 選んだパスの配列。キャンセルは空の配列
export function chooseFolder(): string[] {
    this.fpBook.dialogType = 4;             // msoFileDialogFolderPicker
    return this.fpBook.browse();
}
```

* **デザインのプロパティ:** 共通のプロパティ（`left` / `top` / `width` / `height` / `tabIndex` / `enabled` / `visible` / `tag` / `controlTipText`）と次のもの。既定の大きさは 200×18 ポイント。高さがフォントに足りないときは `TextBox` と同じく `UFV022`（警告）。

  | プロパティ | 内容 | 省略時 |
  |---|---|---|
  | `text` | 欄のパス | `""` |
  | `dialogType` | ダイアログの種類（`msoFileDialogType`。1: Open、2: SaveAs、3: FilePicker、4: FolderPicker） | 3 |
  | `title` / `buttonName` | ダイアログのタイトルと決定ボタンの文字 | ダイアログの既定 |
  | `allowMultiSelect` | 複数のファイルを選べる（`dialogType` 1・3） | `false` |
  | `initialFileName` | 欄が空のときにダイアログが開く場所 | `""` |
  | `initialView` | ダイアログの表示形式（`msoFileDialogView`。0 はダイアログの既定） | 0 |
  | `filters` | ファイルの種類。`[{ "description": "Excel ブック", "extensions": "*.xlsx; *.xlsm" }]`（`dialogType` 1・3） | ダイアログの既定 |
  | `filterIndex` | 最初に選ばれているファイルの種類（1 から） | 1 |
  | `buttonCaption` / `buttonWidth` | ボタンの文字と幅（ポイント） | `...` / 24 |
  | `locked` | 欄を直接編集できなくする（ボタンでは選べる） | `false` |
  | `foreColor` / `backColor` / `font` | 欄の色とフォント（`font` はボタンにも使う） | `TextBox` の既定 |

  検査結果のコードは `UFV025`（`dialogType` が 1〜4 でない、`filters` の形が違う・`dialogType` 2・4 に書いた、`filterIndex` が 1〜1000 か `filters` の範囲の外、`allowMultiSelect` を `dialogType` 2・4 に書いた、`buttonWidth` が 0.75〜1000 の外、`initialView` が 0〜9 の外、下記の部品の名前がほかのコントロールと同じ）。

* **書き込み:** `ras pack` / `ras sync` は、テキスト ボックス `<名前>_Text`（幅は全体からボタンの幅を引いたもの）と、その右端に接するボタン `<名前>_Button`（`TakeFocusOnClick` を `False` にし、押してもフォーカスは欄に残る）として書き込む。ダイアログの設定はボタンの `Tag`（`RAS.FilePicker|type=3|multi=0|title=…|filters=Excel ブック,*.xlsx%3B *.xlsm`。値の `% | = ; ,` は `%25` などにする）に持つ。部品の名前のコントロールはフォームに置けない（`UFV025`）。`ras form pull` は、この 2 つを `FilePicker` に戻して取り込む。

* **コードからの操作:** フォームの `this.<名前>`（ほかのモジュールからは `frmImport.<名前>`）は、同梱のクラス `FilePicker`（`crates/ras-compiler/stdlib/filepicker.ras`）のオブジェクトである。

  | メンバー | 内容 |
  |---|---|
  | `browse()` | ダイアログを表示し、選んだパスを欄に入れて `string[]` で返す。キャンセルしたときは欄を変えず、空の配列を返す（`length` が 0）。欄にパスがあれば、ダイアログはその場所から開く（FolderPicker では末尾に `\` を付けて、そのフォルダーの中から） |
  | `paths` | 欄のパスの配列（読み取り専用）。`;` と改行で区切り、前後の空白と、両端の `"`（エクスプローラーの「パスのコピー」で付く）を外す。空欄なら空の配列 |
  | `path` | 欄の最初のパス（無ければ `""`）。代入すると欄をそのパスにする |
  | `text` | 欄の文字列そのもの。複数のパスは `; ` で区切って入れる |
  | `dialogType` / `title` / `buttonName` / `allowMultiSelect` / `initialFileName` / `initialView` / `filterIndex` | ダイアログの設定（`FileDialog` の同名のプロパティ）。デザインの値から始まる |
  | `addFilter(description, extensions)` / `clearFilters()` | ファイルの種類を足す・すべて外す |
  | `buttonCaption` / `buttonWidth` / `locked` / `visible` / `enabled` / `left` / `top` / `width` / `height` / `tag` / `controlTipText` / `setFocus()` | コントロールと同じ（`tag` は欄の `Tag`） |

  * パスを貼り付けたあと欄からフォーカスが離れると（`Exit`）、`paths` と同じ規則で整えて `; ` 区切りに書き直す（`"C:\a b\x.xlsx"` は `C:\a b\x.xlsx` になる）。
  * Windows のファイル名には `;` を使えるが、欄では区切りとして扱う。
  * VBA から見た `browse()` の戻り値は `String()` で、キャンセルのときは要素の無い（割り当てられていない）配列になる（手書きの VBA で `UBound` を呼ぶとエラー 9）。手書きの VBA からは、`fpBook.Path`（キャンセルなら選ぶ前のまま）か、`Browse` の後の `UBound` をエラー処理で囲んで調べる。

* **イベント:** `@on("<名前>.<イベント>")` は欄（`TextBox`）のイベントを受け取る（`Change`・`Exit`・`KeyDown` など。生成するイベント プロシージャは `fpBook_Text_Change`）。ボタンの `Click` と欄の `Exit` は、コンパイラが生成するイベント プロシージャから、フォームのコードのハンドラより先にクラスに渡す（`fpBook_Button_Click` → `fpBook.RAS_Click`）。`Change` は、ボタンで選んだとき・`path` などに代入したときにも起きる。
* **生成する VBA:** プログレスバー（§14.11.13）と同じく、フォームのコードモジュールに `Public fpBook As FilePicker` を宣言して `UserForm_Initialize` で部品につなぐ。クラス モジュール `FilePicker` と標準モジュール `RAS_FilePicker` は、選択欄を置いたときだけ出力する。
* **デバッグ実行:** フォームのパネル（§14.10.7）では、書き込みと同じ欄とボタンとして描き、同じクラスで操作する。Excel のない実行では、`Application.FileDialog` の `Show` を `getOpenFilename`（SaveAs は `getSaveAsFilename`）と同じく応答する（`ras run --open-file`、テストの `mockGetOpenFilename`。複数のパスは配列、キャンセルは `false`）。応答が無ければ、`FileDialog` は Excel が必要というエラーになる。
* **デザイナー:** ツールボックスの「標準」に `FilePicker` がある。ほかのコントロールと同じく移動・サイズ変更できる。`filters` はプロパティ グリッドでは編集できない（JSON で書く）。

#### 14.11.15 コードで組み立てるダイアログ（`dialog`）

ボタンを選ぶだけのダイアログや、入力欄をいくつか並べて OK / キャンセルを付けたダイアログ、処理の進み具合を出すプログレスバーを、フォームのデザイン（`forms/`）を作らずにコードだけで作る。ライブラリは RAS で書かれた同梱のモジュール `dialog`（`crates/ras-compiler/stdlib/dialog.ras`）。

```typescript
import { Dialog, choose, Progress } from "dialog";
import * as z from "validation";

// 任意のボタンを並べたダイアログ: 押したボタンの番号（0 から）。× と Esc は -1
export function confirmSave() {
    switch (choose("変更を保存しますか？", ["変更を確定", "別名で確定", "キャンセル"], title: "保存", cancel: 2)) {
        case 0: save(); break;
        case 1: saveAs(); break;
        default: return;                                  // キャンセル・×
    }
}

// 入力欄を並べたダイアログ（既定のボタンは OK・キャンセル）
export function exportSheet() {
    const d = new Dialog("エクスポート", "出力の設定を選んでください");
    const kind = d.select("形式", ["CSV", "TSV", "固定長"]);
    const file = d.file("出力先", dialogType: 2).addFilter("CSV", "*.csv").required("出力先を選んでください");
    const head = d.checkbox("見出しを出力する", true);
    const eol = d.radio("改行", ["CRLF", "LF"]);
    const sheets = d.list("シート", worksheets.map(s => s.name), multi: true);
    const memo = d.text("メモ", "", multiline: true).rule(z.string().max(200));
    d.onChange((f) => { eol.enabled = kind.index != 2; });   // 表示中に項目を変える
    if (d.show() != 0) return;                               // 0: OK
    writeFile(file.text, kind.index, head.checked, eol.text, sheets.selected, memo.text);
}

// モードレスのプログレスバー（作るとすぐ表示する。中止ボタンか × で cancelled）
export function rebuild() {
    const last = Sheet1.cells(Sheet1.rows.count, 1).end(xlUp).row;
    const p = new Progress("集計中", max: last);
    for (let r = 1; r <= last; r++) {
        if (p.cancelled) break;
        p.value = r;
        p.message = `${r} / ${last} 行`;
        work(r);
    }
    p.close();
}
```

* **仕組み:** モジュール `dialog` を `import` すると、コントロールの無い空のフォーム `RAS_Dialog`（同梱のデザインとコードビハインド）がプロジェクトに加わり、`ras pack` / `ras sync` がほかのフォームと一緒にブックへ書き込む。`Dialog` / `Progress` は、表示するたびに `new RAS_Dialog()` でインスタンスを作り、`controls.add` でコントロールを並べ、`on`（§12.2.3）でイベントをつなぐ。閉じるとアンロードする。`RAS_Dialog` は `forms/` には現れず、`ras form pull`（名前の指定なし）でも取り出さない。プロジェクトに同じ名前のフォームは置けない（置くとそちらが使われ、ダイアログは動かない）。
* **`choose(message, buttons, title?, cancel = -1, enter = 0)`:** `message` の下に `buttons` を右寄せで並べ、押したボタンの番号を返す。`cancel` は Esc で押すボタン（そのとき戻り値は -1）、`enter` は Enter で押すボタン（MSForms の `Cancel` / `Default`）。タイトルを省略すると `Microsoft Excel`。
* **`new Dialog(title?, message?)`:** 項目を足すメソッドを呼んだ順に、上から 1 列に並べる（見出しは欄の上）。`message` は項目の上の説明。

  | メソッド | 項目 | 値 |
  |---|---|---|
  | `text(label, value?, multiline = false, rows = 4)` | テキスト ボックス（複数行なら Enter で改行） | `text` |
  | `password(label, value?)` | `*` で隠すテキスト ボックス | `text` |
  | `select(label, items, index = 0)` | ドロップダウン リスト（入力はできない） | `index`・`text` |
  | `combo(label, items, value?)` | 入力もできるコンボ ボックス | `text`・`index` |
  | `list(label, items, multi = false, rows = 5)` | リスト ボックス。`multi` なら項目ごとのチェック ボックス（見える行より多ければスクロール） | `index`・`text`・`selected`（`string[]`）・`isPicked(i)` / `pick(i, on)` |
  | `radio(label, items, index = 0)` | オプション ボタン | `index`・`text` |
  | `checkbox(caption, checked = false)` | チェック ボックス | `checked` |
  | `file(label, path?, dialogType = 3, title?)` / `folder(label, path?, title?)` | ファイル・フォルダーの選択欄（§14.11.14 の `FilePicker`。`dialogType` は `Application.FileDialog` の種類） | `text`（パス） |
  | `label(text)` | 文字列だけ | `text` |

  * どのメソッドも項目（`DialogField`）を返す。値は `show()` の前に設定でき、`show()` が戻った後（閉じた後）も読める。同じ `Dialog` をもう一度 `show()` すると、前に閉じたときの値から始まる。
  * `DialogField` のほかのメンバー: `enabled`、`rule(schema)`（`validation` のスキーマ。§14.11.12）、`required(message?)`（`z.string().required(message)`。`checkbox` はチェックを必須にする）、`addFilter(description, extensions)`（`file`）、`hint(text)`（ツールチップ）、`error`（表示しているエラー）、`control`（表示中のコントロール。閉じていれば `null`）。
  * `buttons(captions, cancel = -1, enter = 0)` でボタンを置き換える（既定は OK・キャンセルで、キャンセルが Esc）。`width`（内側の幅。既定 300 ポイント）・`title`・`message` も表示する前に変えられる。
  * **`show()`:** モーダルで表示し、押したボタンの番号を返す。× と Esc（`cancel` のボタン）は -1。それ以外のボタンは、規則のある項目をすべて検証し、エラーがあれば欄の下（規則のある項目のために空けておいた行）に表示して最初のエラーの欄にフォーカスを移し、閉じない。一度検証した項目は、その後の変更のたびに検証し直す。`ok()` は `show() == 0`。
  * **`onChange((f) => …)`:** 項目の値が変わるたびに呼ぶ（`f` は変わった項目）。ハンドラで項目の値・`enabled` を読み書きすると、表示中のコントロールに反映する。**`onSubmit((d) => …)`:** キャンセル以外のボタンで、規則の検証の後に呼び、`false` を返すと閉じない。**`close(result = -1)`:** ハンドラの中から閉じる。
* **`new Progress(caption?, max = 100, title?, cancelable = true, width = 300)`:** モードレスで表示し、すぐに戻る。バー（§14.11.13 の `ProgressBar`。`progressBar` で色なども変えられる）と、その下の 1 行（`message`）、`cancelable` なら「中止」ボタンを並べる。
  * `value`・`min`・`max`・`caption`・`message`・`step(by = 1)`、`cancelled`（中止ボタンか × が押された。押されると「中止中…」にして無効にする）、`close()`（何度呼んでもよい。閉じた後も `value` は最後の値を返す）。
  * × はフォームを閉じずに `cancelled` を `true` にする（閉じるのは `close()`）。値を変えたときと `cancelled` を読んだとき、前の描き直しから 0.1 秒以上たっていれば（`max` に達したときはすぐに）、`Repaint` と `DoEvents` で描き直し、ボタンの操作を受け取る。
* **生成する VBA:** 標準モジュール `RAS_Dialogs`、クラス モジュール `Dialog`・`DialogField`・`Progress`・`RAS_DialogHost` と、使った部品（`ProgressBar`・`FilePicker`・`ValidationSchema` など）、`on` のクラス（`RAS_On_CommandButton_Click` など）、フォーム `RAS_Dialog`。`×` の扱いだけを `RAS_Dialog` のコード（`UserForm_QueryClose`）が受け持つ。
* **デバッグ実行:** フォームのパネル（§14.10.7）に表示し、操作できる。モードレスのフォームは、表示中に `DoEvents` が呼ばれるたびに変更を描き、パネルの操作をその場で受け取る（待たない）。Excel のないテスト・`ras run` では、ほかのフォームと同じく表示はエラー 429（下の応答を与えれば表示しないので動く）。
* **応答（`answerDialog`）:** ボタンを押した後の流れを、テスト・`ras run`・`ras excel run`（§14.17）で通しで確かめるため、`choose` / `Dialog.show()` に表示せずに応答させる。`import { answerDialog } from "dialog"` の `answerDialog(answer)` で応答を足すと、次に表示する `choose` / `show()` が表示の代わりに使う（足した順に使う）。CLI では `ras run --dialog <応答>` / `ras excel run --dialog <応答>`（繰り返し指定できる）、デバッグ実行では `launch.json` の `answers` の `"dialog": ["…"]`。
  ```typescript
  answerDialog("別名で確定");                            // choose のボタン（文字列か 0 から数えた番号）
  answerDialog("形式=TSV|出力先=C:/out.tsv|見出しを出力する=false|シート=A,C|OK");
  answerDialog("×");                                    // タイトル バーの ×（-1 を返す）
  ```
  * 応答は `|` で区切った部分の並び。`=` のある部分は項目の値（見出しで指定する。`checkbox` は文字列、見出しの無い項目は `#番号`）、無い部分は押すボタン（文字列か番号。`×` か `-1` は ×）。ボタンを省くと Enter のボタン（`enter`）。値は、テキスト・パスワード・コンボ・ファイルは文字列、`select`・`radio`・`list` は選択肢の文字列か番号、複数選択の `list` は `,` で区切った選択肢、`checkbox` は `true` / `false`。
  * フォームを作ってコントロールを並べ（表示はしない）、値をコントロールに入れ（表示中の入力と同じく `onChange` が動く）、ボタンを押したときと同じ処理（規則の検証・`onSubmit`）をする。閉じなければ（検証のエラー・`onSubmit` が `false`）、理由（項目とエラー）を付けたエラー 5 にする。見出し・ボタン・選択肢が無いときもエラー 5。Excel の中でも同じ VBA（MSForms のコントロールとイベント）を通る。
  * `answeredDialogs(): string[]` は応答したダイアログ（`「タイトル」 メッセージ → ボタン`）、`unusedDialogAnswers(): string[]` は使わなかった応答を返し、記録を消す。`ras run` / `ras excel run` は両方を表示する（`[Dialog] …`・「使わなかった応答」。`--json` では `dialogs` の `kind: "dialog"`、`ras excel run` は `answeredDialogs`・`unusedAnswers`）。
  * `answerDialog` と、`ras excel run` が読む `RAS_DialogReport` は、プロジェクトが呼ばなくても VBA に出力する（`RAS_Dialog` のコードが参照する）。
  * `ras test --excel` で VBA にしたテストファイル（§14.12.7）でも、応答で閉じないときのエラー 5 を `toThrow(5)` で確かめられる。`Progress` は応答の対象ではない（モードレスで待たない）。
* **制限:** 配置は 1 列だけで、項目の大きさは文字数からの目安（フォームのフォントの Yu Gothic UI 10pt）。項目の追加・削除は表示する前だけ。複数選択のリストはリスト ボックスではなくチェック ボックスの並び（RAS では `ListBox.Selected(i)` に代入できないため）。

#### 14.11.16 アンカー（`anchor`）

親（フォーム・`Frame`・`MultiPage`）の大きさが変わったときにコントロールが距離を保つ辺を、Windows フォームの `Anchor` と同じ考え方で指定する。MSForms にはこのプロパティが無いため、生成するコードが `UserForm_Resize` でコントロールを動かす。

```json
{ "id": "ok", "name": "btnOK", "type": "CommandButton", "left": 150, "top": 140, "anchor": "bottom,right" },
{ "id": "note", "name": "txtNote", "type": "TextBox", "left": 8, "top": 8, "width": 220, "height": 120, "anchor": "top,bottom,left,right" }
```

* **値:** `top`・`bottom`・`left`・`right` をカンマ（または空白・`|`）で区切って並べた文字列（大文字小文字は区別しない。同じ辺を 2 度書けない）、またはどの辺にも固定しない `none`。省略時は `top,left`（動かない）。デザイナーは `top,bottom,left,right` の順の小文字で書き込み、`top,left` にすると `anchor` を削除する。それ以外の値はエラー（`UFV026`）。`Page`（`MultiPage` から大きさが決まる）と `ProgressBar` には書けない（`UFV005`）。
* **動き方:** 親の内側の幅が `dw`、高さが `dh` 変わったとき、横は `left` と `right` の両方なら幅が `dw` 伸び（0 未満にはならない）、`right` だけなら `dw` 右へ動き、どちらも無ければ `dw / 2` 動き（中央を保つ）、`left` だけなら動かない。縦も `top`・`bottom` で同じ。幅（高さ）が伸び縮みする `Frame`・`MultiPage` は、同じ量をその中のコントロール（`MultiPage` はそのページのコントロール）に伝える。`FilePicker`（§14.11.14）は、左右の両方のときはテキスト ボックスが伸び、ボタンが右へ動く。
* **生成する VBA:** アンカーを持つコントロールがあれば、管理領域に `RAS_FormResize` を生成し、`UserForm_Resize` から呼ぶ（コードビハインドに `UserForm_Resize` があれば、その先頭に `RAS_FormResize '--- RAS ---` の 1 行を挿入する。無ければ呼ぶだけの `UserForm_Resize` も生成する）。前回からの内側の大きさ（`InsideWidth` / `InsideHeight`）の差だけ、コントロールの `Left`・`Top`・`Width`・`Height` を変える。`RAS_FormInit`（§14.11.5）が表示スケールに合わせてフォームの大きさを直す（§14.11.10）前後は動かさない（`RAS_FormResize 1` / `RAS_FormResize 2`）。コードで `Width` / `Height` を変えたとき、`resizable`（§14.11.17）のフォームをユーザーがリサイズしたときに働く。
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
* `RAS_FormResize` はコードビハインドで使えない名前になる。デザイナー ストレージにはアンカーが無いため、`ras form pull` は既存の `.form.json` の `anchor` を、同じ名前のコントロールに引き継ぐ。
* **デバッグ実行:** フォームの `width` / `height` を変えると、同じ規則でコントロールを動かしてから `UserForm.Resize` のハンドラを呼ぶ。
* **デザイナー:** プロパティ グリッドの Anchor（レイアウト）で、Visual Studio と同じ十字の図のバーをクリックして辺を選ぶ。フォームや `Frame`・`MultiPage` のサイズを変えると（ドラッグ中のプレビューも）、同じ規則でコントロールが動く。フォームは、固定した辺からはみ出す・伸び縮みするコントロールが 1pt を下回る大きさより小さくできない。

#### 14.11.17 フォームのサイズ変更（`resizable`・最小／最大のサイズ）

ユーザーがフォームの枠をドラッグしてサイズを変えられるようにし、内側のサイズの範囲を決める。Windows フォームの `FormBorderStyle.Sizable`・`MinimumSize`・`MaximumSize` に当たる。MSForms にはどれも無いため、デザイナー ストレージには書き込まず、生成するコードが行う。アンカー（§14.11.16）と組み合わせると、ユーザーのリサイズにコントロールが追従する。

```json
"form": {
  "name": "frmNote", "width": 240, "height": 180,
  "resizable": true, "minimumWidth": 200, "minimumHeight": 150, "maximumWidth": 480
}
```

* **値:** `resizable` は真偽値（省略時は `false`）。`minimumWidth`・`minimumHeight`・`maximumWidth`・`maximumHeight` は `width` / `height` と同じく内側（`InsideWidth` / `InsideHeight`）のポイントで、0 以上（`UFV016`）。0 か省略は制限なし。最小が最大より大きいとき、`width` / `height`（省略時は 240 / 180）が範囲の外にあるときはエラー（`UFV027`）。
* **リサイズ:** `resizable` のフォームは、`RAS_FormInit`（§14.11.5）がランタイムの `RAS_FormSizable Me` を呼び、Windows API でウィンドウにサイズ変更の枠（`WS_THICKFRAME`）を付けてから、内側のサイズを直す（§14.11.10）。ランタイム（`RAS_Runtime`）には、プロジェクトに `resizable` のフォームがあるときだけ `RAS_FormSizable` と、その `Declare`（`shlwapi` の `IUnknown_GetWindow`、`user32` の `GetWindowLongW`・`SetWindowLongW`・`SetWindowPos`）が入る。Windows API が使えない環境（Mac の Excel）では何もしない。
  ```vb
  Private Sub RAS_FormInit()
      RAS_FormSizable Me
      If Abs(Me.InsideWidth - 240) >= 1 Then Me.Width = Me.Width + 240 - Me.InsideWidth
      If Abs(Me.InsideHeight - 180) >= 1 Then Me.Height = Me.Height + 180 - Me.InsideHeight
  End Sub
  ```
* **最小・最大:** どれかを指定すると `RAS_FormResize`（§14.11.16）を生成して `UserForm_Resize` から呼び、範囲の外のサイズを近いほうの端に戻してから、アンカーのコントロールを動かす。ユーザーのリサイズにも、コードで `Width` / `Height` を変えたときにも働く（`resizable` でなくても）。戻すときの `UserForm_Resize` では何もしない（`busy`）。ウィンドウはピクセル単位なので、1pt 未満の違いは戻さない。ドラッグ中は、範囲の外のサイズが一瞬表示されることがある（ウィンドウ メッセージを横取り（サブクラス化）しないため）。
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
* `ras form pull` は、既存の `.form.json` の `resizable` と最小・最大を引き継ぐ。
* **デバッグ実行:** `resizable` のフォームは、パネルの右端・下端・右下の角をドラッグしてサイズを変えられる。コードで `width` / `height` を変えたときも含め、範囲に収めてからアンカーのコントロールを動かし、`UserForm.Resize` のハンドラを呼ぶ。
* **デザイナー:** プロパティ グリッドのレイアウトに Resizable・MinimumWidth・MinimumHeight・MaximumWidth・MaximumHeight。フォームのサイズは、ドラッグでも Width / Height の入力でも範囲に収まり、範囲の外になる最小・最大を設定するとフォームのサイズもそこまで変わる（Visual Studio と同じ）。

#### 14.11.18 プレースホルダー（`placeholder`）

`TextBox` が空でフォーカスを持たないあいだ、ボックスの上に灰色のヒントを表示する（HTML の `placeholder` に当たる）。MSForms には無いため、書き込みでボックスに重ねたラベルを足し、生成するコードが表示・非表示を切り替える。

```json
{ "id": "name", "name": "txtName", "type": "TextBox", "left": 12, "top": 12, "width": 160, "height": 18, "placeholder": "名前を入力" }
```

* **値:** 文字列。空文字列か省略はプレースホルダーなし。`TextBox` だけに書ける。
* **書き込み:** ボックスのすぐ後ろ（手前の z-order）にラベル `<名前>_Placeholder` を足す。ラベルは、ボックスの内側（縁から 3pt）に重ね、背景は透明、文字色は `grayText`、フォント・`textAlign` はボックスと同じ、`wordWrap` はボックスの `multiLine`、`mousePointer` は 3（`fmMousePointerIBeam`）、`Tag` は `RAS.Placeholder`。ボックスに `text` / `value` があるときは非表示で書き込む。ほかのコントロールにこの名前は付けられない（`UFV028`）。`ras form pull` は、`Tag` が `RAS.Placeholder` のラベルを、同じ親の同名のボックスの `placeholder` に戻す。
* **生成する VBA:** 管理領域に `RAS_Placeholder`（表示・非表示）と `RAS_PlaceholderClick` を生成し、次のイベント プロシージャから呼ぶ。コードビハインドに同じイベント プロシージャがあれば、その先頭に `… '--- RAS ---` の行を挿入する（無ければ呼ぶだけのものを生成する）。
  * ラベルの `MouseUp`: ラベルを非表示にして、ボックスに `SetFocus` する（ボックスが無効のときは何もしない）。
  * ボックスの `Enter`: 非表示にする。`Exit`: ボックスが空なら表示する。`Change`: 空で、フォーカスが無いときに表示する（コードで `text` を変えたとき）。
  * ボックスを含む `Frame` / `MultiPage` の `Enter` / `Exit`: MSForms は、フォーカスが `Frame` / `MultiPage` に出入りするとき中のコントロールの `Enter` / `Exit` を起こさないため、そのとき表示を決め直す。
  * `UserForm_Activate`: 表示した時点でフォーカスを持つボックスのものを非表示にする。
  ```vb
  Private Sub txtName_Enter()
      RAS_Placeholder Me.txtName, Me.txtName_Placeholder, 1
  End Sub

  Private Sub txtName_Placeholder_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
      RAS_PlaceholderClick Me.txtName, Me.txtName_Placeholder
  End Sub
  ```
  ラベルは表示するときにボックスの位置に合わせ、アンカー（§14.11.16）ではボックスと一緒に動く。コードでボックスの `Visible` を変えたときは、次に表示を決め直すとき（`Change`・フォーカスの出入り）に合わせる。
* **デバッグ実行:** ラベルは作らず、パネルがボックスの上に同じヒントを重ねて表示する（I ビームのポインター、ボタンを離すとボックスにフォーカス）。
* **デザイナー:** プロパティ グリッドの外観に Placeholder。空のボックスは、キャンバスにもヒントを灰色で表示する。

### 14.12 テスト（`ras test`）

RAS のプログラムを、Excel を起動せずに自動テストする。テストは vitest / Jest と同じ形（`describe` / `test` / `expect`）で書き、デバッグ実行と同じ JavaScript ランタイム（§14.10）とExcel 互換レイヤー（§14.10.8）で実行する。Mac・Linux・Excel の無い Windows・CI で同じ結果になることを目的とする。

#### 14.12.1 方針

* **本体のソースにテストを書かない:** テストは `test/` の `*.test.ras` に置く（§14.12.2）。`src/` のモジュールにテストを書くこと（vitest の in-source testing に当たるもの）はできない。
* **ブックに入れない:** テストファイルとテスト用のヘルパーは `ras build` / `ras pack` / `ras sync` / `ras watch` の出力に含めない。`ras check` と LSP は型チェック・リントの対象にする。
* **静的に列挙できる:** `describe` / `test` はファイルのトップレベルと `describe` の中にだけ書け、名前は文字列リテラルに限る（§14.12.3）。実行しなくても、コンパイラと LSP がテストの一覧（名前・位置・入れ子）を得られる。
* **既定はExcel 互換レイヤー:** Windows で Excel があっても、既定ではExcel 互換レイヤーで実行する（結果が環境に依存しないようにするため）。実際の Excel に対して実行するには `--excel` を指定する（§14.12.7）。
* **VBA ビルドの検証ではない:** デバッグ実行と同じく、最適化（§8〜§10.4）は適用しない。意味論の違いは §14.10.4・§14.10.5、互換レイヤーと Excel の違いは §14.10.8 のとおり。

#### 14.12.2 ファイル

| パス | 内容 |
|---|---|
| `test/**/*.test.ras` | テストファイル。1 ファイルが 1 つのテストスイートになる |
| `test/**/*.ras`（`.test.ras` 以外） | テスト用のヘルパーモジュール。テストファイルから `import` できる。テストの API（§14.12.4〜§14.12.6）を使える |
| `test/fixtures/` | テストで読み込むブック（`.xlsx` / `.xlsm`）やテキスト ファイルの置き場所（慣例。§14.12.5 の `useWorkbook` はプロジェクトのルート基準の任意のパスを受け付ける） |
| `build/test/` | `ras test` が出力する JavaScript とソースマップ、失敗したテストのブック（§14.12.8）。実行のたびに作り直す |

* **テスト対象の参照:** テストファイルは、`src/` と `forms/` のモジュールの `export` されたものを `import` して使う（`import { lastRow } from "src/report";`。パスはプロジェクトのフォルダーから。§12.1.3）。`export` されていない関数は呼べない。シートのコード名（`Sheet1`）、`thisWorkbook` などのグローバルは、通常のモジュールと同じく使える。
* **逆向きの参照は不可:** `src/` / `forms/` のモジュールから `test/` のファイルを `import` するとエラー（`E0701`）。
* **場所の変更:** `ras.toml` の `[test]` `include` で、テストファイルとみなすパターンを変更できる（§14.12.9）。`include` に一致するファイルはすべてテスト側（ビルドに含めない）として扱う。

#### 14.12.3 テストファイルに書けるもの

テストファイルのトップレベルに書けるのは次のものだけである。

* `import`
* 関数・クラス・構造体・列挙型・型エイリアスの宣言（`export` は不要。付けても意味を持たない）
* `const` / `let` の宣言（フック（§14.12.4）とテストの間で値を共有するため）
* `describe` / `test`（`it`）/ `beforeAll` / `afterAll` / `beforeEach` / `afterEach` の呼び出し文

`describe` の本体（ラムダ）に書けるのは、`const` / `let` の宣言と、`describe` / `test` / フックの呼び出し文だけである。それ以外の文（`ws.cells(1, 1).value = 1;`、`for` など）はエラー（`E0702`）。準備の処理はフックかテストの本体に書く。

* `describe` / `test` の第 1 引数（名前）は文字列リテラルでなければならない（`E0703`）。テンプレート文字列や変数は使えない。
* `test.each` / `describe.each` の表（§14.12.4）は任意の式でよい。配列リテラルのときは、一覧（LSP・`--list`）にケースごとの名前を出す。それ以外の式のときは、実行するまでケースが分からないため、一覧には名前のテンプレートを 1 つだけ出す。
* `@macro` / `@init` / `@udf` / `@on` / `@ribbon` と、トップレベルの文による `Main`（§12.4）は書けない（`E0704`）。拡張メソッドはヘルパーモジュールで宣言して `import` すれば使える。
* テストの本体・フックは通常のラムダ（§4）であり、`describe` の中の `let` を捕捉して読み書きできる。

```typescript
// test/report.test.ras
import { rebuildReport, lastRow } from "src/report";

describe("lastRow", () => {
    beforeEach(() => useWorkbook("test/fixtures/sales.xlsx"));

    test("データの最終行を返す", () => {
        expect(Sheet1.lastRow()).toBe(120);
    });

    test.each([[1, 120], [3, 98]])("列 %i の最終行は %i", (col: int, want: int) => {
        expect(Sheet1.lastRow(col)).toBe(want);
    });
});

describe("rebuildReport", () => {
    let last: int;

    beforeAll(() => {
        useWorkbook("test/fixtures/sales.xlsx");
        last = Sheet1.lastRow();
    });

    test("C 列に行番号の 2 倍を書く", () => {
        rebuildReport();
        expect(Sheet1.cells(2, 3).value).toBe(4);
        expect(Sheet1.cells(last, 3).value).toBe(last * 2);
    });

    test("空のシートではエラーにしない", () => {
        Sheet1.cells.clearContents();
        expect(() => rebuildReport()).not.toThrow();
    });
});
```

#### 14.12.4 テストの宣言とフック

テストファイルとテスト用のヘルパーモジュールでは、次の名前を `import` なしで使える（同梱の型定義 `ras:test`。ほかのモジュールでは使えない）。ユーザーが同じ名前を宣言した場合は、その宣言が優先する。

| API | 内容 |
|---|---|
| `describe(name, body)` | テストをまとめる。入れ子にできる。テストの名前は `describe` の名前と ` > ` でつないだもの（`lastRow > データの最終行を返す`）になる |
| `test(name, body, options?)` / `it(...)` | テストを宣言する。`body` は引数なしのラムダ。`options` は `{ timeout: int }`（ミリ秒） |
| `test.skip` / `describe.skip` | 実行しない（結果は「スキップ」） |
| `test.only` / `describe.only` | そのファイルで `only` の付いたものだけを実行する。`--ci`（§14.12.7）のときは、`only` があるとエラーにする（消し忘れを防ぐため） |
| `test.todo(name)` | 本体のない予定のテスト（結果は「未実装」） |
| `test.each(table)(name, body)` / `describe.each(...)` | 表の行ごとにテストを作る。行がタプル・配列なら要素を `body` の引数に、構造体なら構造体を 1 つの引数に渡す。名前には `%s`（文字列化）・`%i` / `%d`（整数）・`%f`（実数）・`%%`・`$フィールド名`（構造体の行）を書ける |
| `beforeAll(fn)` / `afterAll(fn)` | その `describe`（トップレベルならファイル）の最初のテストの前・最後のテストの後に 1 回実行する |
| `beforeEach(fn)` / `afterEach(fn)` | その `describe` の中の各テストの前・後に実行する。外側の `beforeEach` から順に、`afterEach` は内側から順に実行する |

* **実行順:** ファイルの中のテストは書いた順に、1 つずつ実行する（並行しない）。ファイルどうしは並行して実行してよい（§14.12.6 の分離があるため結果は変わらない）。Excel 互換レイヤーで実行するときは、ファイルごとに別のプロセスで、CPU の数まで並行して実行し、結果はファイルの順に表示する（表示はファイルが終わってから）。`--sequence`（§14.12.7）、`--excel`、`--inspect-brk`、`--bail` では 1 ファイルずつ実行する。
* **フックの失敗:** `beforeAll` が失敗すると、その `describe` のテストはすべて失敗になる（本体は実行しない）。`beforeEach` が失敗すると、そのテストの本体は実行せず失敗にし、`afterEach` は実行する。
* **タイムアウト:** 既定は 1 テスト 10 秒（`[test]` `timeout-ms`）。超えるとテストを失敗にし、そのファイルの実行を打ち切る（残りのテストは失敗になる）。JavaScript の実行を途中で止められないため、プロセスごと終了させる。
* **`async` は無い:** テストの本体は同期的に実行する。`sleep` / `waitUntil`・`DoEvents` はデバッグ実行と同じ動作になる。

#### 14.12.5 ブックとテストの分離

* **ファイルごとに新しいランタイム:** テストファイルごとに新しいランタイム（モジュール変数・`@init`・アプリケーションの状態・Excel 互換レイヤー）で実行する。モジュール初期化と `@init` は、そのファイルで最初にテスト対象のモジュールを使う前に 1 回だけ実行する（§14.10.2 と同じ）。同じファイルの中では、モジュール変数はテストをまたいで残る（vitest と同じ）。
* **ブックはテストごとに戻す:** 各テストの開始時に、ブックの状態（開いているブック、すべてのセル・書式・名前・シート・選択範囲・計算モード・コピー中の範囲）を、そのテストを囲む `beforeAll` をすべて実行し終えた時点の状態に戻す。そのあと `beforeEach` を実行する。テストやその `beforeEach` での変更は、次のテストに持ち越さない。`beforeAll` での準備（セルの書き込みなど）は、各テストの開始時点の状態に含まれる。
* **既定のブック:** `ras.toml` の `workbook`（§15.2）。`workbook` が無いときは、シートが 1 つの空のブックで始める。
* **`useWorkbook(path: string): Excel.Workbook`:** プロジェクトのブックを、`path`（プロジェクトのルート基準）のブックの内容に置き換える。ブックのコード名（`Sheet1` など）はプロジェクトのブックのまま、`path` のブックのシートに対応付ける（シートの順に対応付け、`path` のブックの方がシートが多ければ残りは名前だけで参照できる）。`beforeAll` / `beforeEach` / テストの本体で呼べる。元のファイルは書き換えない。
* **`Workbooks.Open`:** テストからの `Workbooks.Open` は、デバッグ実行と同じくファイルを読み込み、元のファイルは書き換えない（§14.10.8）。開いたブックもテストの開始時に閉じた状態に戻る（`beforeAll` で開いたものは開いたまま）。
* **ファイル システム:** `Scripting.FileSystemObject` による読み書きは、実際のファイル システムに対して行う（戻さない）。テストで書き込むファイルは、`tempDir(): string`（テストごとに作り、テストの終了後に削除する空のフォルダー）の中に置く。テストで読むファイルは、`projectDir(): string`（プロジェクトのルートの絶対パス）を基準に探す。
* **イベント:** ブック・シートの `@on` のハンドラは、デバッグ実行（§14.10.8）と同じく、テストの操作に応じて呼び出す。ハンドラで捕捉されなかったエラーは、デバッグ実行では実行を止めないが、テストではそのテストを失敗にする（`[test]` `event-errors = "ignore"` で止めないようにできる）。

#### 14.12.6 `expect` と置き換え（モック）

**`expect(actual)`** は、次の判定（マッチャ）を持つ。`.not` を付けると判定を逆にする。失敗すると、テストを止めて期待値と実際の値（配列・構造体は差分）を表示する。

| マッチャ | 判定 |
|---|---|
| `toBe(expected)` | RAS の `==` と同じ比較（数値は型をまたいで値で比較、文字列は大文字小文字を区別、オブジェクトは同一性（`Is`）） |
| `toEqual(expected)` | 配列・構造体・タプル・`Map` を要素ごとに比較する。`Range.value` の 2 次元配列と配列リテラル（`[[1, 2], [3, 4]]`）を比べられる |
| `toBeCloseTo(expected, digits = 2)` | `actual` と `expected` の差の絶対値が `10 ^ -digits / 2` 未満 |
| `toBeGreaterThan` / `toBeGreaterThanOrEqual` / `toBeLessThan` / `toBeLessThanOrEqual` | 数値・日付・文字列の大小 |
| `toBeTruthy()` / `toBeFalsy()` | RAS の条件式と同じ判定 |
| `toBeEmpty()` | `Empty`（空のセルの値） |
| `toBeNothing()` | `Nothing` |
| `toContain(item)` | 配列の要素、または文字列の部分文字列 |
| `toHaveLength(n)` | 配列・文字列の長さ |
| `toMatch(pattern: string)` | 文字列が正規表現（`VBScript.RegExp` の構文）に一致する |
| `toThrow(expected?)` | `actual` は引数なしのラムダ。実行してエラーが起きれば成功。`expected` が整数ならエラー番号、文字列なら説明に含まれる文字列で絞る |
| `toMatchSnapshot(hint?)` | 値を、前に記録したもの（スナップショット）と比べる。下の「スナップショット」を参照 |

* `expect` の型は `expect<T>(actual: T)` で、`toBe` / `toEqual` の期待値は `T` に代入できる型でなければならない（型エラー）。`actual` が `any` のときは任意の値を受け付ける。
* マッチャの失敗は、`try` / `catch`（§5）では捕捉されない（テストの中で `catch` しても必ず失敗として報告する）。
* **スナップショット:** `toMatchSnapshot` は、値をテキストにしたもの（配列・`Map`・構造体は要素を 1 行ずつ、文字列は `"…"` で改行・タブを `\n`・`\t` と書く）を、テストファイルと同じフォルダーの `__snapshots__/<テストファイル名>.snap` に記録したものと比べる。
  * 記録の名前は `<テストのフルネーム>[: <hint>] <番号>`（番号はそのテストの中で同じ名前の何回目か）。ファイルは `=== <名前> ===` の行と値の行を並べたテキストで、差分を読める。リポジトリーにコミットする。
  * 記録が無ければ記録して成功にする（`--ci` では記録せず失敗にする）。違えば、違う最初の行（記録・実際）を示して失敗にする。`ras test -u`（`--update-snapshots`）は違うものを記録し直す。
  * どのテストも使わなくなった記録は「使われていない」と表示する。ファイルのすべてのテストを実行した `-u`（`-t` での絞り込み・`skip`・`only`・`--bail` での打ち切りが無いとき）が削除する。失敗したテストの記録は使われたものとして扱う。
  * フックの中・`not.toMatchSnapshot` はエラー 5。

**ダイアログと外部の呼び出しの置き換え:** デバッグ実行では応答を固定しているもの（§14.10.8）を、テストから差し替える。置き換えはテストの終了時に元に戻る（`beforeEach` で設定すれば、その `describe` のテストすべてに効く）。

| API | 内容 |
|---|---|
| `mockMsgBox(handler)` | `msgBox` の代わりに `handler(prompt, buttons, title)` を呼び、その戻り値（`vbYes` など）を返す。省略時は `vbOK` |
| `mockInputBox(handler)` | `inputBox` と `application.inputBox` の代わりに `handler(prompt, title, defaultValue)` を呼ぶ |
| `mockGetOpenFilename(handler)` / `mockGetSaveAsFilename(handler)` | ファイルの選択ダイアログの代わりに `handler(...)` を呼ぶ（キャンセルは `false` を返す） |
| `mockRun(macroName, handler)` | `application.run(macroName, ...)`（手書き VBA の呼び出し）の代わりに `handler(...args)` を呼ぶ |
| `mockCreateObject(progId, factory)` | `createObject(progId)` / `new` で、`factory()` の返すオブジェクトを使う（互換レイヤーに無い COM オブジェクトを、同じメンバーを持つ RAS のクラスで置き換える） |

* 置き換えた関数は、呼び出しの記録を持つ（`const m = mockMsgBox(...); expect(m.calls.length).toBe(1); expect(m.calls[0].prompt).toContain("完了");`）。
* 置き換えていないダイアログは、デバッグ実行と同じ応答（§14.10.8）をし、テストの結果に警告として表示する（`--ci` ではテストを失敗にする）。
* **利用者の操作:** `simulate(...events: string[])` は利用者の操作を行い、そのイベントを起こす（`@on` のハンドラが動く）。書き方は `ras run --event`（§14.13）と同じ（`simulate("enter:Sheet1!A2=10")`、`simulate("open", "click:Sheet1!btnRun")`）。ハンドラのエラーはテストの失敗になる。`--excel` では使えない（実行時エラー 445）。
* **出力:** `printed(): string[]` は、そのテストの中で `debug.print` が出力した行を返す。`debug.print` の出力は、テストが失敗したときにだけ結果に表示する。

#### 14.12.7 `ras test`

```sh
ras test                          # すべてのテストを実行
ras test test/report.test.ras     # ファイルを指定
ras test -t "lastRow"             # 名前（describe > test）に含まれる文字列で絞る
ras test --list                   # 実行せずに一覧を出す
ras test --reporter json          # 結果を JSON で出力（エディタ・AI エージェント向け）
ras test --watch                  # 変更を監視して、影響するテストファイルを実行し直す
```

| オプション | 内容 |
|---|---|
| `[<file>...]` | 実行するテストファイル（またはフォルダー）。省略時は `include` に一致するすべて |
| `-t, --name <text>` | フルネームに `text` を含むテストだけを実行する（`describe` で絞ると、その中のテストすべて） |
| `--list` | テストを列挙する（§14.12.3 により実行しない）。`--reporter json` と合わせると、ファイル・名前・位置（行・列）・入れ子の木を出力する |
| `--reporter <pretty\|json\|junit>` | 出力の形式。既定は `pretty`。`json` は 1 行 1 イベント（ファイルの開始、テストの結果、全体の集計）の JSON Lines、`junit` は JUnit XML |
| `--watch` | ソースの変更で、変更されたモジュールを（推移的に）`import` しているテストファイルを実行し直す |
| `--excel` | Excel 互換レイヤーではなく、実際の Excel に対して実行する（Windows のみ）。下の「`--excel`」を参照 |
| `--ci` | `test.only` と、置き換えていないダイアログと、記録の無いスナップショットをエラーにする |
| `-u, --update-snapshots` | スナップショットを記録し直し、使われていないものを削除する |
| `--sequence` | テストファイルを 1 つずつ実行する |
| `--bail <n>` | 失敗が `n` 件になったら打ち切る |
| `--inspect-brk[=[<host>:]<port>]` | テストファイルを実行する Node をインスペクター付き（既定 `127.0.0.1:0`）で起動し、デバッガーが接続するまで最初の行で止める。タイムアウトは無効になる。インスペクターのアドレスは、`--reporter json` では `{ "type": "inspector", "file", "url", "pid" }` のイベントで、ほかでは標準エラー出力に出す。VS Code 拡張のテストのデバッグ実行（§14.12.10）が使う |

* **`--excel`:** テストの JavaScript を、Excel 互換レイヤーの代わりに `ras_com.node`（§14.10.3）を介して実際の Excel に対して実行する。
  * **Excel とブック:** `ras excel`（§14.17）と同じく、そのためだけに Excel を起動し（画面の外に表示し、VBE のエラー トラップを「エラー処理対象外のエラーで中断」にする。§14.17）、`project.workbook` のコピーにプロジェクトを書き込んだもの（`build/test/excel/<ブック名>`。`.xlsx` は `.xlsm`）を開く。ユーザーの Excel と元のブックは使わない。`@on` のハンドラは、書き込んだ VBA として Excel が呼ぶ。
  * **テストファイルを VBA で実行する:** テストの API のうち次のものだけを使うテストファイルは、ファイルごと VBA にしてコピーに書き込み、テストを 1 つずつ Excel の中で実行する（`[test]` `excel-calls = "vba"`、既定）。テストもフックもプロジェクトのコード（クラス・モジュールの変数を含む）もすべて `ras pack` が書くのと同じ VBA を通るので、VBA への変換の誤りもテストで見つかる。
    * **使えるもの:** `describe` / `test` / `it`（`.skip` / `.only` / `.todo` / `.each`）、`beforeAll` / `afterAll` / `beforeEach` / `afterEach`、`expect(…)` に続けて書いたマッチャ（`.not` を含む。`toMatchSnapshot` を除く）、`tempDir`、`projectDir`。`expect` と、マッチャに渡す値は構造体でないもの。
    * **使えないもの（ファイルごと JavaScript で実行する）:** `mock*`・`printed`・`simulate`・`useWorkbook`・`toMatchSnapshot`、`expect(…)` を変数に入れてから判定を書く形、構造体の `expect`。理由はファイルの結果の後に表示する（下の「JavaScript で実行したファイルの表示」）。
    * **しくみ:** テストファイルの `describe` / `test` / フックは、コピーに加えるモジュール `RAS_Test` の呼び出しになり（マッチャは `RAS_Test.Match "toBe", 否定, 実際の値, ファイル, 行, 期待値`）、ファイルのトップレベルの文は VBA のモジュールの `Main` になる。JavaScript の側は今までどおりテストを記録して番号を付け、テストごとにブックを開き直してから `Application.Run` で `RAS_TestRun`（`Main`、テストの番号、テストの数、`projectDir`、`tempDir`）を呼ぶ。`RAS_TestRun` は `Main` でテストを記録し直し、そのテストを囲む `describe` の `beforeAll`・`beforeEach` を外側から、テストの本体、`afterEach`・`afterAll` を内側から実行して、結果（成功・失敗、失敗したマッチャの期待値と実際の値、`.ras` のファイルと行）を返す。テストの記録の数が JavaScript の側と違えば、テストを失敗にする。
    * **JavaScript で実行するときとの違い:** テストごとにブックを開き直すので、VBA の状態（モジュールの変数）はテストをまたいで残らない。そのため、`beforeAll` / `afterAll` はテストごとに、そのテストの前後に実行する。テストの本体・フックのアロー関数で起きたエラーは、そのアロー関数のクラスで記録する（`RAS_TestTrap`）。プロジェクトや `dialog` モジュールのクラスのメソッドから出るエラーも、`toThrow` で確かめられる（起動した Excel では VBE のエラー トラップを「エラー処理対象外のエラーで中断」にするので、クラスで中断せず呼び出し元に届く。§14.17）。エラーの位置は、エラーを記録した関数の `.ras` の位置か、無ければアロー関数の中の行（`[build] erl` が要る）。
  * **プロジェクトの関数の呼び出し:** テストファイルを VBA で実行できないとき、テストから呼ぶ `src/` のモジュールの関数は、JavaScript ではなく、コピーに書き込んだ VBA として Excel の中で実行する（`[test]` `excel-calls = "vba"`、既定）。セルを 1 つずつ COM で読み書きする代わりに、呼び出し 1 回が `Application.Run` 1 回になり、VBA と同じ速さで動く（様式2Eチェッカーの報告書の確認 1 件が 154 秒から 9 秒）。出荷する VBA そのものを確かめることにもなる。
    * **ブリッジ:** `ras test` はコピーにモジュール `RAS_TestBridge` を加える（プロジェクトのブックと `build/` には書かない）。`export` された関数（`@on` のハンドラ、ジェネリック、アクセサー、拡張メソッドを除く）のうち、引数と戻り値が数値・文字列・`boolean`・日付・列挙型・`any` / `cellValue`・Excel のオブジェクト（`Excel.*`）だけのもの（`byref` と残余引数は除く）に、それを呼ぶプロシージャを 1 つずつ置く。プロシージャはマクロと同じくプロジェクトを初期化し（§12.3）、渡された数の引数で関数を呼ぶ（省略できる引数は省略できる）。配列・`Map`・構造体・RAS のクラスを受け渡す関数は JavaScript で実行する。
    * **テストファイルごとの判断:** テストファイル（とそれが `import` するテスト用のモジュール）が、プロジェクトのモジュールを、ブリッジで呼べる関数を呼ぶことでしか使わないときに限り、そのファイルの呼び出しを VBA にする。プロジェクトのクラスの生成・ほかの関数・モジュールの変数を使うファイル、置き換え（`mock*`）・`printed`・`simulate` を使うファイルは、すべて JavaScript で実行する（プロジェクトのコードの一部を VBA、一部を JavaScript で実行すると、モジュールの変数が別々になるため。`printed` は VBA の `Debug.Print` を受け取れないため）。`--inspect-brk` でも JavaScript で実行する（ブレークポイントのため）。オブジェクトリテラル（`{ timeout: 120000 }` など）のためにコンパイラが作るクラス（`RAS_Obj1`）がほかのテストファイルに置かれているだけのときは、そのファイルの `import` はたどらない。
    * **JavaScript で実行したファイルの表示:** ブリッジがあるのに JavaScript で実行したテストファイルは、ファイルの結果の後に「プロジェクトのコードを VBA でなく JavaScript で実行しました（<理由> を使うため）」と表示する（`--reporter json` では `{"type": "excelCalls", "file", "vba": false, "reason"}`）。そのファイルでは、`ras pack` で書く VBA の不具合（VBA への変換の誤り）は見つからない。理由は、使っているモジュールのメンバー（`Batch.checkedBooks` など）、`mockRun` などの API、`debugger`（`--inspect-brk`）。
    * **呼び出しごとの判断:** `any` の引数が RAS のオブジェクト・配列のとき、途中の引数を省略したとき、`useWorkbook` でプロジェクトのブックを別のブックに置き換えているときは、その呼び出しを JavaScript で実行する。
    * **エラー:** VBA で起きたエラーは、同じ番号・説明の実行時エラーとしてテストに返る。エラーが通った関数のエラー処理（`try` など。`[build] erl` の行番号が要る）が記録した `.ras` の位置があればそれを、無ければテストの呼び出しの位置を示す（VBA は、エラー処理の無いプロシージャのどの行でエラーが起きたかを呼び出し元に返せないため）。
  * **テストごとのブック:** テストの開始時に、開いているブックをすべて保存せずに閉じ、`describe` の開始時（`beforeAll` の後）のコピーを開き直す。ただし、前に開き直した（またはコピーを取った）後に Excel のオブジェクトを 1 度も呼んでいなければ（純粋な関数のテスト）、ブックは変わっていないので開き直さない（`VBScript.RegExp` など、Node のプロセスの中の COM オブジェクトの呼び出しは数えない）。`useWorkbook` は、ファイルのコピーをプロジェクトのブックの代わりに開き、シートの順にコード名を対応付ける。失敗したテストのブック（§14.12.8）は `SaveCopyAs` で保存する（形式は元のブックのまま）。
  * **ダイアログ:** §14.10.6 のダイアログ監視を `dismiss` で動かす（応答する人がいないため）。
  * **時間:** JavaScript で実行するテストでは、Excel の呼び出しはプロセス間の COM 呼び出し（1 回 0.2〜2 ミリ秒。表示している Excel では、非表示のときの数倍かかる）になるため、セルを 1 つずつ読み書きするテストは互換レイヤーや VBA よりかなり遅い（様式2Eチェッカーの例で VBA の約 20 倍）。プロジェクトの関数をブリッジで呼ぶテストは VBA とほぼ同じ速さになる。タイムアウトは `timeout-ms`（テストごとの指定を含む）の 10 倍にする。テストファイルを打ち切った後は Excel を起動し直す。
  * **`ras test` を止めたとき:** `ras test` が起動した Excel と Node のプロセスは、`ras test` が終わると（Ctrl+C、外からの強制終了でも）Windows が終了させる（終了時に閉じるジョブ オブジェクトに入れる）。それができなかったときのために、起動した Excel のプロセス番号と起動時刻を `build/.test-excel` に書き、次の `ras test` が `build/test` を書き直す前に、まだ動いていればそのプロセスだけを終了させる（番号と起動時刻が両方合うものだけ。利用者の Excel は終了させない）。残った Excel が `build/test` のファイルをつかみ、次のテストが「別のプロセスが使用中」で動かなくなるのを防ぐ。
  * **パス:** `thisWorkbook.path` はコピーのフォルダーになる。テストのファイルの場所は `projectDir()` を基準にする。
* **終了コード:** すべて成功（スキップ・未実装を含む）なら 0、失敗があれば 1、コンパイル エラーなどでテストを実行できなければ 2。
* **コンパイル:** テストの前に `ras check` と同じ検査を行い、エラーがあれば実行しない。テストファイルの型エラーも同じ。
* **失敗の表示:** テストの名前、失敗したマッチャ（期待値・実際の値・差分）または実行時エラー（VBA のエラー番号と説明）、`.ras` の位置（ソースマップ、§14.10.2）、`debug.print` の出力、そのテストのブック（§14.12.8）のパスを表示する。

`--reporter json` のテストの結果のイベントは次の形にする。

```json
{"type":"test","file":"test/report.test.ras","name":["rebuildReport","C 列に行番号の 2 倍を書く"],
 "line":21,"status":"failed","durationMs":38,
 "failure":{"kind":"expect","matcher":"toBe","expected":"240","actual":"0",
            "location":{"file":"test/report.test.ras","line":24,"column":9}},
 "printed":[],"workbook":"build/test/workbooks/report.test/rebuildReport > C 列に行番号の 2 倍を書く.xlsx"}
```

* `status` は `passed` / `failed` / `skipped` / `todo`。`failure.kind` は `expect`（マッチャの失敗）/ `error`（実行時エラー。`code`・`description`・`location` を持つ）/ `timeout` / `hook`（フックの失敗）。

#### 14.12.8 失敗したテストのブック

* 失敗したテストについて、失敗した時点のブック（プロジェクトのブックと、テストで開いたブック）を `build/test/workbooks/<テストファイル名>/<テストのフルネーム>.xlsx` に保存する（保存の方法と制限は §14.10.8 と同じ。VBA プロジェクトは含まない）。テストが何を書き込んだかを、Excel やほかのツールで確かめられる。
* 失敗したテストの結果には、保存したブックごとに、テストの初め（そのテストを囲む `beforeAll` を実行し終えた時点）からのセルの差分（§14.14 の `ras book diff` と同じ形式。人向けの表示では先頭の 20 セル）を示す。`--reporter json` では `diffs`（`[{ "workbook", "diff" }]`、`diff` は `ras book diff --format json` と同じ）。テストの中で `useWorkbook` などで開いたブックは、初めの状態がないので示さない。`--excel` では、テストを始めた時点のブックのコピー（`.start/`）と比べて示す。
* `[test]` `save-workbooks = "always"` で成功したテストのブックも保存する。`"never"` で保存しない。
* ファイル名に使えない文字（`> ` の `>` など）は `_` に置き換える（`rebuildReport _ C 列に行番号の 2 倍を書く.xlsx`）。テストで開いたほかのブックは `<テストのフルネーム> - <ブック名>.xlsx`。
* ブックを保存するときは、そのテストを始めた時点（そのテストを囲む `beforeAll` の後。§14.12.5）のブックも、同じ名前で `.start/` の下（`build/test/workbooks/<テストファイル名>/.start/<テストのフルネーム>.xlsx`）に保存する。エディタはこれと比べて、テストが変えたセルを示す（§14.12.10）。テストの中で開いたブックには無い。

#### 14.12.9 `ras.toml` の `[test]`

```toml
[test]
include = ["test/**/*.test.ras"]   # テストファイルのパターン（プロジェクトのルート基準）
timeout-ms = 10000                 # 1 テストのタイムアウト
excel = "standIn"                  # "standIn"（既定）/ "com"（--excel と同じ）
save-workbooks = "failed"          # "failed"（既定）/ "always" / "never"
event-errors = "fail"              # "fail"（既定）/ "ignore"（§14.12.5）
excel-calls = "vba"                # --excel でテストから呼ぶプロジェクトの関数: "vba"（既定。書き込んだ VBA）/ "js"（JavaScript。§14.12.7）
```

#### 14.12.10 エディタ

* **テスト エクスプローラー:** VS Code 拡張は `ras test --list --reporter json` の結果を VS Code のテスト エクスプローラー（Testing API）に表示し、実行結果（`--reporter json`）を反映する。失敗したマッチャの位置にメッセージ（期待値と実際の値）を表示する。
* **失敗したテストのブック:** 結果にブック（§14.12.8。`--reporter json` の `workbook`）のあるテストでは、失敗のメッセージのボタン（`testing/message/content`）と右クリック（`testing/message/context`）、テスト エクスプローラーのテストの右クリック（`testing/item/context`）、コマンド「RAS: 失敗したテストのブックをシートプレビューで表示」（`ras.test.openWorkbook`。引数が無ければ、保存されたブックのあるテストから選ぶ）で、そのブックをシートプレビュー（§14.14 のエディタ）に表示する。`.start/` のテストを始めた時点のブックとの差分（`ras book view --diff`）を強調し、それが無いプロジェクトのブックはプロジェクトのブック（`ras.toml` の `workbook`）と比べる。テストが複数のブックを保存していれば、どれを表示するかを選ぶ。読み取り専用で表示する。
* **実行・デバッグ:** テストの実行とデバッグは、テスト エクスプローラーと、テストファイルの `test` / `describe` の行の左の余白に VS Code が表示するボタン（右クリックで「テストのデバッグ」）から行う（CodeLens は出さない）。「デバッグ」はデバッグ実行（§14.10）と同じく、ブレークポイント・ステップ実行でそのテストを実行する（`beforeAll` / `beforeEach` を含む）。VS Code 拡張は `ras test --inspect-brk --reporter json` を実行し、`inspector` のイベントごとにデバッガーを接続する。
* **補完・型:** テストファイルでは、テストの API（§14.12.4〜§14.12.6）を補完・クイック情報に出す。`src/` のモジュールでは出さない。
* **テストの生成:** `src/` のモジュールの `export` された関数（本体があり、`@on` / `@init` でないもの）の上に「テストを生成」を表示する（VS Code 拡張は CodeLens とコマンド `RAS: テストを生成`（カーソルのある関数）、プレイグラウンドはエディタの関数の上の行）。押すと、その関数のテストの雛形をテストファイル `test/<モジュールのキー>.test.ras`（`src/util/str.ras` なら `test/util/str.test.ras`）に追加し、追加したテストの行を開く。言語サーバーのコマンドは `ras.generateTest`（引数 `{ uri, name }` または `{ uri, position }`。結果は `{ uri, path, created, edits, line }`）、プレイグラウンドの wasm は `generateTest(input, path, name)`。
  * **雛形:** `describe("<関数名>")` の中の `test` 1 つ。引数（省略できるもの・残余引数を除く）を型の注釈を付けた `const` にして型に合った仮の値（整数 `0`、実数 `0.0`、文字列 `""`、`boolean` は `false`、日付 `dateSerial(2000, 1, 1)`、配列 `[]`、`Map` は `new Map<K, V>()`、構造体は省略できないフィールドのリテラル、タプルは要素のリテラル、列挙型は最初のメンバー、関数型は仮の値を返すラムダ、`Excel.Worksheet` はブックの最初のシートのコード名（ブックが無ければ `thisWorkbook.worksheets(1)`）、`Excel.Range` はその `range("A1")`、`Excel.Workbook` は `thisWorkbook`、ほかのオブジェクトは `null`）を入れ、関数を呼ぶ。拡張メソッドは `this` の引数を `target` にして `target.f(...)` と呼ぶ。戻り値は型に応じたマッチャ（実数は `toBeCloseTo`、配列・構造体・`Map` は `toEqual`、オブジェクトは `not.toBeNothing`、`any` / `cellValue` は `toBe("")`、ほかは `toBe`）で仮の値と比べる。戻り値の無い関数は、呼び出しの後に、セルの値を確かめる例をコメントで書く。引数のある関数には `test.todo("境界の値（…）")` も加える。雛形は型チェックを通り、そのまま実行できる（仮の値を期待する値に書き換えて使う）。
  * **`import`:** 関数と、注釈に使う `src/` のモジュールの型（列挙型・構造体・クラス）を `import` する。`export` されていない型は注釈を書かず、推論に任せる。
  * **既存のテストファイル:** ファイルがあれば、同じモジュールからの `import { … }` に名前を加え（無ければ最後の `import` の次の行に `import` を書き、`import` が無ければ先頭に書く）、トップレベルの `describe("<関数名>", () => { … })` があればその本体の最後に、無ければファイルの最後に新しい `describe` を加える。保存していないエディタの内容があれば、それに加える。

#### 14.12.11 制限

* VBA ビルド（実際の VBA として実行するテスト）は行わない。最適化（一括転送・インライン展開など）を通したコードの検証は、従来どおり実機で行う。
* モジュールのモック（`import` したモジュールの関数の置き換え）、テストの並行実行（ファイルの中）は無い。
* ユーザーフォームの表示（`frmInput.show()`）は、テストではエラー（445）になる。フォームのコードビハインドの `export function` は呼べる。
* `--excel` での実行は、Excel が起こすイベント（ユーザーの操作によるもの）やダイアログの扱いがデバッグ実行（§14.10.6）と同じであり、`mock*` の置き換えは RAS から呼ぶ `msgBox` などにだけ効く（手書き VBA の出すダイアログには効かない）。

### 14.13 CLI からの実行（`ras run`）

デバッグ実行（§14.10）を VS Code なしで行う。AI エージェントのように CLI でしか作業できない場合や、テストにしにくい一度きりの確認に使う。

```sh
ras run Report.rebuildReport              # 実行して結果を表示
ras run rebuildReport --json              # 結果を JSON で出力（モジュール名は、1 つに決まれば省ける）
ras run --list                            # 実行できる関数の一覧
ras run ask --msgbox vbYes --inputbox "2026/4"
```

* **ブックの VBA を動かす（`--vba <ブック>`。試験的）:** プロジェクトの代わりに、ブックの VBA を §14.10.12 のとおり変換して実行する（`ras.toml` は要らない。`--project` は使わない）。変換したプロジェクトとブックの写しを一時フォルダー（`--vba-dir <フォルダー>` で指定できる）に書き、そこで `ras run` と同じに動かす（`--list`・`--json`・`--arg`・`--event` などもそのまま使える）。変換の結果（プロシージャの数、動かないプロシージャ、変換できない文）は標準エラーに出す。元のブックは書き換えない。変換した結果をコンパイルできないときは、エラーを出して終了コード 2 で終わる。
* **実行:** デバッグ用の JavaScript を `build/debug/` に出力し（`ras build --target js` と同じ）、JavaScript のランタイムで `ras-main.js` を実行する。Excel の操作は、Windows でも常にExcel 互換レイヤー（§14.10.8）に対して行う。
* **ランタイム:** 環境変数 `RAS_NODE`、PATH の `node`、VS Code の実行ファイル（`ELECTRON_RUN_AS_NODE` で Node として動かす）の順に探す。Excel 互換レイヤーのアドオンは、環境変数 `RAS_BOOK_ADDON`、`ras` と同じフォルダーの `ras_book.node` の順に探す。`ras test` も同じ。
* **表示するもの:** `debug.print` の行（実行中に表示）、表示したダイアログとその応答、実行時エラー（VBA のエラー番号・説明・`.ras` の位置）、変更されたセルの差分（§14.14 の `diff` と同じ形式。読み込んだファイルと、保存した `build/debug/workbooks/` のブックを比べる）。`--no-diff` で差分を出さない。
* **ダイアログの応答:** `--msgbox <vbYes など>`・`--inputbox <文字列>`・`--open-file <パス>`・`--save-file <パス>`（`false` でキャンセル）を、表示される順に指定する。`dialog` モジュールの `choose` / `Dialog.show()` には `--dialog <応答>`（§14.11.15 の `answerDialog` と同じ書き方。表示せずに応答する）。指定のない `msgBox` は `vbOK`、`inputBox` は既定値（無ければキャンセル）で、その旨を表示する。応答のないファイルの選択ダイアログはエラー 445。
* **引数のある関数:** `ras run Module.f --arg 3 --arg 支店A` は、引数のある関数（`@udf` の関数も）を、`--arg` の値を順に引数にして呼ぶ。値は引数の型に変換する（`int` / `long` などは VBA の `CInt` / `CLng` と同じ丸め、`double` は数値、`boolean` は `true` / `false`、`date` は `2026/4/1` の形、`string` はそのまま、`any` は数値として読めれば数値）。変換できなければ実行時エラー 13、数が合わなければ 450 にする。戻り値と、`byref` の引数の実行後の値を表示する（`--json` では `result` と `byref`）。`ras run --list` は、引数を与えて呼べる関数をシグネチャとともに別に示す。
* **イベント（`@on` のハンドラ）:** `--event` は利用者の操作を互換レイヤーで行い、そのイベントを起こす（シートのパネルの実行モード（§14.14）と同じ）。`open`（`Workbook.Open`）、`activate:シート`、`select:シート!A1`（`SelectionChange`）、`enter:シート!A1=値`（`Change`。`=` の後が空ならクリア）、`double-click:シート!A1` / `right-click:シート!A1`（`BeforeDoubleClick` / `BeforeRightClick`）、`click:シート!名前`（ActiveX コントロールなら `Click` など、図形・フォームコントロールなら `@on("<名前>.Click")` のハンドラ）。シートは見出しの名前かコード名。複数与えると順に行い、関数を指定したときはその後に行う。関数を省いて `--event` だけでもよい。ハンドラのエラーは結果の `eventErrors` に入る。
* **置き換え:** `--replace-run <マクロ名>=<モジュール名.関数名>` は、`application.run` で呼ぶ手書き VBA（および `types/*.d.ras` に宣言した手書きの関数）の代わりに、プロジェクトの関数を呼ぶ。`--replace-object <ProgID>=<モジュール名.クラス名>` は、`createObject` / `new` で作る COM オブジェクトの代わりに、プロジェクトのクラスのインスタンス（関数を指定したときは、その戻り値）を使う。テストの `mockRun` / `mockCreateObject`（§14.12.6）と同じ仕組みである。指定した関数・クラスが無ければ、呼ばれた時点でエラーにする。
* **デバッグ実行での指定:** VS Code のデバッグ実行（§14.10）では、同じものを `launch.json` の `answers` に書く: `{ "msgBox": ["vbYes"], "inputBox": ["2026/4"], "openFile": [], "saveFile": [], "dialog": ["OK"], "run": { "Legacy": "Mocks.legacy" }, "createObject": { "ADODB.Connection": "Mocks.FakeConnection" } }`。応答の指定のないダイアログは、これまでどおりに表示・応答する。実際の Excel に接続している場合も、RAS から呼ぶ `msgBox` / `inputBox` / `application.run` / `createObject` に効く（手書き VBA の出すダイアログには効かない）。
* **`--view`:** 実行後のブックをグリッドで表示する HTML を `build/view/<ブック名>.html` に作る（§14.14 の `view`。変更されたセルを強調する）。
* **`--json`:** `entry`・`ok`・`printed`（`debug.print` の行）・`dialogs`（`kind`・`prompt`・`answer`・`answered`）・`error`（`code`・`description`・`source`・`file`・`line`）・`eventErrors`・`notes`・`workbooks`（`name`・`file`・`source`・`diff`）を 1 つのオブジェクトで出力する。
* **終了コード:** 正常に終われば 0、実行時エラーで終われば 1、コンパイル エラーなどで実行できなければ 2。

### 14.14 ブックの中身をテキストで見る・比べる（`ras book`）

`.xlsx` / `.xlsm` を Excel なしでテキストにする。AI エージェントがシートの構成やセルの内容を推測せずに済むようにし、人間が実行結果を確かめる手段にもなる。読み取りはExcel 互換レイヤーと同じ `crates/ras-workbook` で行う。

```sh
ras book dump Book.xlsm                                   # シートの一覧、使用範囲、数式、名前、テーブル
ras book dump Book.xlsm --sheet Sheet1 --range A1:F20     # セルの値・数式
ras book dump Book.xlsm --sheet Sheet1 --format csv       # text（既定）/ json / csv / markdown
ras book dump Book.xlsm --sheet Sheet1 --styles           # 書式（フォント・塗りつぶし・罫線）も出力する
ras book diff before.xlsm build/debug/workbooks/Book.xlsm # セルと構造の差分
ras book diff before.xlsm after.xlsm --styles             # 書式の差分も出力する
ras book diff before.xlsm after.xlsm -o diff.csv          # 差分をファイルに書き出す（csv / md / json / html）
ras book grep りんご                                      # 全シートの検索（シート!番地 <タブ> 内容）
```

* **`dump`（シートの指定なし）:** シートごとに、名前・コード名・表示状態・使用範囲・値のあるセルと数式の数・結合セル・フィルター・テーブル・入力規則・条件付き書式・メモ（セルと文字列）・ハイパーリンク（セルとリンク先）・図形とコントロール（オブジェクト。種類・名前・左上と右下のセル・VBA での名前・文字・マクロ、グラフは種類・系列・タイトル・凡例、コントロールはリンクするセル・入力範囲・値）・表示（ウィンドウ枠の固定・分割・倍率・改ページ プレビュー・枠線と見出しとゼロの非表示のうち既定と違うもの）・アウトライン（グループ化した行と列のレベル・詳細を表示していない集計行と集計列・集計の位置）・ページ設定（用紙・向き・拡大縮小・余白・ヘッダーとフッター・印刷タイトルなどのうち既定と違うもの。余白は cm）・シートの保護（パスワードの有無と許可する操作）と、数式を出力する。ハイパーリンクからシートの保護までと、ブックの外部リンク（名前の後）は、`ras book edit` の `object`・`link`・`duplicate` などで変える前の確認に使う（JSON では `hyperlinks`・`objects`・`window`・`outline`・`pageSetup`・`comments`（スレッド形式のコメント: セル・作成者・日時・本文・返信・解決済み）・`protection`・`externalLinks`、ブックの保護はブックの `protection`）。`--sheet` でもシートの情報に出す。下や右へ同じ形でコピーされた数式（R1C1 形式で同じもの）は、範囲と先頭のセルの数式で 1 行にまとめる。続けてブックの名前定義を出力する。ブックを省略すると `ras.toml` の `workbook`。
* **`dump --sheet`:** 値のあるセルを 1 行に 1 つ、`番地 <タブ> 値`（数式のセルは `番地 <タブ> 数式 <タブ> → 値`）で出力する。文字列は `"..."`、日付は `2026-04-01`、エラー値は `#N/A` の形。`--sheet` はシート名・コード名・1 から始まる番号で、複数指定できる。`--range` は `A1:F20` または `Sheet1!A1:F20`。`--formats` で表示形式とセルの表示（`Text`）も出力する。
* **書式（`dump --sheet --styles`）:** セルの値の後に、書式（フォント・塗りつぶし・罫線）がブックの既定（標準スタイルのフォントとサイズ、塗りつぶしなし、罫線なし）と違うセルを、同じ書式のセルをまとめて `範囲 <タブ> 書式` で出力する（例: `A1:C1	bold, fill #FFFF00, border-bottom thin`）。範囲は、行の中で隣り合うセルを 1 つにし、同じ列にわたる下の行とつなげたもの（`A1:C2,E2`）。書式は既定と違うものだけを、`font "メイリオ"`・`size 14`・`bold`・`italic`・`underline single`・`strike`・`color #FF0000`（フォントの色。黒は出さない）・`fill #FFFF00`（単色でない模様は `gray125 #FF0000` の形、グラデーションは `gradient`）・`border-left` / `border-right` / `border-top` / `border-bottom` / `border-diagonal-down` / `border-diagonal-up`（線の種類 `thin`・`medium`・`double` などと、黒以外の色）の順に出す。上下左右の罫線が同じなら `border thin` とまとめる。テーマの色は RGB にして出す。値のないセルも対象。行・列全体の書式と、配置・保護・条件付き書式・テーブルのスタイルは対象外。`json` では `defaultFont`（`name`・`size`）と `styles`（`range` と `style`。`style` は `{"bold": true, "size": 14, "fill": "#FFFF00", "border": {"bottom": "thin"}}` の形）、`markdown` では「書式」の節に出す。`csv` では使えない。
* **大きなシート:** 既定では 200 行 × 50 列まで（`--max-rows` / `--max-cols`、`--all` で上限なし）を出力し、打ち切ったときは出力した範囲を示す。
* **形式:** `json` はシートの情報と `cells`（`address`・`row`・`column`・`type`・`value`・`formula`、`--formats` で `numberFormat`・`text`）、`csv` / `markdown` はセルの表示を表にしたもの。
* **`diff`:** シートを名前で対応付け、セルごとに値・数式・表示形式を比べる。構造の差分として、シートの追加・削除・名前の変更（中身が同じ、または同じ位置で 1 つずつ入れ替わったもの）と、行・列の挿入・削除（セルの並びからの推定。行・列ごとの中身を最長共通部分列で対応付け、複数箇所の挿入・削除も上から順に出す。対応付ける部分が大きすぎるときは推定しない）を出力する。行と列の両方が挿入・削除されたときは、一方の軸の行（列）を中身の半分以上が同じもの（セルの位置を問わない）で対応付けてから、もう一方の軸を対応付ける（行だけ・列だけ・両方の対応付けのうち、残る差分の最も少ないものを使う）。挿入・削除でずれただけのセルは差分にしない。ずれた上で変わったセルは、比較元での番地も示す（`C6（← D7）`。JSON では `from`）。削除した行・列にあったセルは、比較元での番地と内容をその構造の差分の下に示す（JSON では構造の `cells`）。名前定義の差分も出力する。
* **`diff` の形式と書き出し:** `--format` は `text`（既定）・`json`・`csv`（1 行に 1 件の変更。列は `kind,sheet,address,from,before,beforeFormula,after,afterFormula,detail`。`kind` は `cellChanged`・`cellAdded`・`cellRemoved`・`cellDeleted`（削除した行・列のセル。`from` に比較元の番地）・`rowsInserted`・`rowsDeleted`・`columnsInserted`・`columnsDeleted`・`sheetAdded`・`sheetRemoved`・`sheetRenamed`・`nameAdded` などと、リンク・オブジェクトなどの種類）・`markdown`（構造の一覧と、シートごとのセルの表）・`html`（`ras book view AFTER --diff BEFORE` と同じページ）。`-o` / `--output` でファイルに書き出す（`--format` が無ければ拡張子 `.csv`・`.json`・`.md`・`.html`・`.txt` で形式を決める。csv は Excel で開けるように BOM を付ける）。`--max-cells`（既定 200）は text と markdown のセルの数の上限で、`--all` で上限なし（html では 500 行 × 100 列の表示の上限もなくす）。シートプレビューで比べたときも、同じ形式で書き出せる（§14.14 のグリッド表示）。
* **`diff --styles`:** セルの書式（`dump --styles` と同じ、フォント・塗りつぶし・罫線のうち既定と違うもの）も比べる。値のない書式だけのセルも比べる。書式の変わったセルは `番地 <タブ> 値 <タブ> 書式 fill #FFFF00 → #00B0F0, bold なし → あり` の形（値も変わったときは `値 → 値` の後）、新しいセルは `書式 bold, fill #FFFF00` の形で出力する。`--format json` では、セルの `before` / `after` に `style`（既定と違うときだけ）を加える。`--styles` を付けなければ、書式は比べない（`ras run` の実行結果の差分、`ras excel` の比較も書式を比べない）。
* **終了コード:** `diff` は差分が無ければ 0、あれば 1。読み取れなければ 2。
* **`diff` のリンク・オブジェクトなど:** `ras book diff` は、ハイパーリンク（セルで対応付け）・図形とコントロール（描画の番号で対応付けるので、名前を変えた図形も同じものとして比べる）・表示・アウトライン・ページ設定・スレッド形式のコメント（セルで対応付け）・シートの保護・外部リンク・ブックの保護の追加（`+`）・削除（`-`）・変更（`~`）も出力する（JSON では `others`）。`ras run`・`ras test` の差分はセルと構造と名前だけ。
* **`grep`:** 表示されているすべてのシート（`--hidden` で非表示のシートも。`--sheet` でシートを指定）のセルを、シートプレビューの検索（Ctrl+F）と同じ条件で検索し、見つかったセルを `シート!番地 <タブ> 内容` で 1 行に 1 つ、シートの順・行の順に出力する（名前に空白などのあるシートは `'売上 2026'!B2`、セルの中の改行は `\n`）。検索する文字列は Excel と同じく `*` が任意の文字列、`?` が 1 文字、`~` が次の文字そのもの（`~*`）。`--look-in` は `formulas`（既定。数式、数式でないセルは入力した値）・`values`（セルの表示）・`notes`（メモ）。`--match-case` で大文字と小文字を区別し、`--whole` でセルの内容全体が一致するものだけにする。件数は標準エラーに出す。`--format json` では `{ "file", "found": [{ "sheet", "codeName", "address", "row", "column", "text" }] }`。見つかれば終了コード 0、見つからなければ 1、読み取れなければ 2。
* **対象外（`dump` / `diff`）:** 配置・保護などの書式（`--styles` はフォント・塗りつぶし・罫線だけ）、列の幅・行の高さ、図形の書式（塗りつぶし・線など）とグラフの中身、VBA のコードの差分（`ras unpack` で取り出して比べる）。

**グリッド表示（`ras book view`）:** Excel 互換レイヤーは書式を保持するが描画しないため、人がシートを目で見るための表示を別に持つ。

```sh
ras book view Book.xlsx                                        # build/view/Book.html を作る（--open でブラウザーで開く）
ras book view build/debug/workbooks/Book.xlsx --diff Book.xlsx # 変更されたセルを強調する
ras run Report.rebuildReport --view                            # 実行後のブックを、変更を強調して表示する
```

* **出力:** ほかのファイルを参照しない 1 つの HTML（`-o` で出力先、`--stdout` で標準出力）。行番号・列見出しの付いたグリッド、シートの見出し、選択したセルの番地と数式（または値）を表示する。グリッドは Excel と同じく、データのない範囲にも枠線を引いて画面の端まで続き、スクロールに合わせて行・列が増える（非表示の行・列と、シートの「枠線を表示しない」設定に従う）。
* **数式:** 数式のセルを選ぶと、数式バーに数式を出し、その中のセル参照を色分けして、参照先のセルを同じ色の枠で囲む（Excel で数式を編集するときと同じ）。数式のセルにマウスを置くと数式をツールヒントに出す。バーの「数式の表示」（Ctrl+` / Ctrl+Shift+@）で、Excel の「数式の表示」と同じく、セルに値の代わりに数式（値のセルは入力したままの値）を表示し、列の幅を 2 倍にする。
* **名前ボックス・ジャンプ:** 名前ボックスはアクティブセルの番地（選択範囲が定義された名前の範囲と同じなら、その名前）を表示する。名前ボックスにセル番地・範囲（`B2:D5`、`3:5`、`B:D`、`Sheet2!A1`）・定義された名前を入力して Enter を押すと、そこを選択する（ほかのシートならそのシートに切り替える。名前はそのシートのものを先に探す）。Ctrl+G（編集できるグリッドでは F5 も。ブラウザーでは F5 は再読み込みのまま）で「ジャンプ」（名前の一覧と参照先の入力）を出す。
* **検索（Ctrl+F）:** 検索する文字列、検索場所（シート・ブック）、検索対象（数式・値・メモ）、大文字と小文字の区別、セル内容が完全に同一のものだけ、を指定して、「次を検索」（Enter。Shift+Enter で前）でアクティブセルの次（行の順）の一致するセルへ移動し、「すべて検索」で一致するセルの一覧（クリックで移動）を出す。`*`・`?`・`~` は Excel と同じワイルドカード。描いている範囲（「大きなシート」）のセルが対象。
* **ステータスバー:** 2 つ以上のセルを選択していると、空でないセルの数（データの個数）と、数値（日付を含む）のセルの平均・合計を出す（非表示の行・列のセルは数えない）。Excel 2021 と同じく、平均・合計はアクティブセルの表示形式で出し（標準なら 11 文字までの標準の表示。桁区切りは付けない。時刻だけの形式は `[h]:mm:ss`）、エラー値のセルがあればデータの個数だけを出す。ページが適用できない表示形式（分数・条件・和暦など）は標準で出す。左には「準備完了」「入力」「編集」「参照」（数式に参照を入れている間）を出す。
* **メモ・入力規則・ウィンドウ枠の固定:** メモ（コメント）のあるセルの右上に赤い三角を描き、マウスを置くとメモ（作成者と本文）を出す。リストの入力規則のセルを選ぶと、セルの右にボタンを出し（ファイルで「ドロップダウン リストから選択する」が外されていれば出さない）、入力時メッセージがあればセルの下に出す。リストの値は `"a,b,c"`、セル範囲（ほかのシートも）、名前で指定したものを読む（空のセルは除く。1000 個まで）。ウィンドウ枠の固定は、固定した行・列をスクロールしても画面に残し（その上の図形・選択範囲・参照の枠も一緒に残る）、境目に線を引く。固定の左上がスクロールしてあるファイル（`topLeftCell` が A1 でない）は、その上の行・左の列も固定して描く。
* **描くもの:** セルの表示（表示形式を適用したもの）、フォント（名前・大きさ・太字・斜体・下線・取り消し線・色。文字ごとに書式を設定した文字列（リッチテキスト）は、文字ごとのフォント（上付き・下付きも）で描き、高さを指定していない行は Excel と同じく最も大きい文字に合わせる）、塗りつぶし、罫線、横・縦の配置（指定のない数値・日付は右、真偽値・エラー値は中央）、折り返し、インデント、列幅・行の高さ、非表示の行・列（詰めて表示し、境目を示す）、結合セル、フィルターの見出し、シート見出しの色、非表示のシート。右のセルが空の文字列は、Excel と同じくはみ出して表示する（はみ出した範囲と塗りつぶしたセルには枠線を引かない）。行番号・列見出しは Excel 2021 と同じ大きさ（11pt の游ゴシック、列見出しの高さ 24 px。ズームに合わせて拡大・縮小する）。数式がエラー値になるセルには、Excel のエラー チェックと同じ緑の三角を左上に描く。シートを開いたときは、ファイルに保存された選択範囲（アクティブなウィンドウ枠のもの）を選ぶ。
* **`--diff <before>`:** `before` との差分（`diff` と同じ比較）のあるセルに印を付け、変更の一覧（クリックでそのセルへ移動）と、変更前の内容を表示する。挿入した行・列は見出しを緑にし、行・列を削除した位置には見出しの上（列では左）に赤い線を引く（マウスを置くと、削除したセルの比較元での番地と内容を出す）。一覧には、シートごとに行・列の挿入と削除（削除したセルの一覧を開ける）と、ずれた上で変わったセルの比較元での番地（`← D7`）を出す。一覧の上の切り替えで、グリッドと「行の差分」を切り替える。行の差分は GitHub の差分と同じ形で、シートごとに、変わった行とその前後 2 行を、比較元（見出し「前」）と表示しているブック（「後」）の行番号・−（赤。削除した行と、変わった行の変更前）・+（緑。挿入した行と、変わった行の変更後）を付けて表に出す（変わったセルは濃い色、挿入した列は緑、削除した列は赤の取り消し線、セルの無いところは斜線。行番号と列の見出しはグリッドと同じ灰色の見出しで、挿入・削除したものは文字の色を緑・赤にする）。表示しない行は「⋯ 行 9〜28（20 行）」にたたみ、クリックで開く。行番号のクリックでグリッドのその行へ移る。見出しには追加・削除した行の数と、行・列の挿入と削除を出す。ページは前回選んだほうで開き、選んでいなければ、ブックを比べる操作（`ras book diff --format html`・`ras book view --diff-rows`・VS Code の「RAS: ブックを比較」・RAS on web の［ほかのブックと比較…］）では行の差分、ほかではグリッドで開く。ページを表示しているもの（VS Code のシートプレビュー、プレイグラウンド、RAS on web）があれば、一覧の［書き出す…］で差分を CSV・Markdown・テキスト・JSON・HTML のファイルに書き出す（`ras book diff -o` と同じもの）。
* **大きなシート:** 既定では 1 シート 500 行 × 100 列まで（`--all` で上限なし）。
* **`--sheet <シート>`:** 最初に表示するシートをコード名かシート名で指定する（両方に当たるときはコード名のシート。無ければエラー）。指定が無ければ、前回表示したシート、変更のある最初のシート、アクティブなシートの順に選ぶ。
* **図形・画像・コントロール:** シートの描画にあるもの（マクロを登録してクリックで実行できるもの）をセルの上に重ねて描く。図形（既定の図形すべてとフリーフォーム、塗り・線・矢印・影・光彩・反射、文字と縦書き）、テキストボックス、ワードアート（文字の変形・グラデーション・輪郭・影）、コネクタ、グループ、SmartArt（Excel が保存している描画（`xl/diagrams/drawingN.xml`）から。Excel はシートの SmartArt の枠の大きさを 0 × 0 で保存するので、大きさはアンカーから決める）、画像（PNG・JPEG・GIF・SVG など。EMF は GDI のレコード（線・図形・パス・文字・ビットマップ・変換・クリップ）を SVG にして描く。EMF+ だけの EMF と WMF は「表示できない形式の画像」の枠）、埋め込みオブジェクト（その絵を、オブジェクトの図形の塗りつぶしの上・線の下に描く。Excel の新しいオブジェクトは白の塗りつぶしと黒の 0.75pt の線。絵が無い・描けない場合は、ファイルのアイコンとその下に名前（埋め込んだファイルの名前。ファイルでなければプログラムの名前）を、Excel のアイコンの絵と同じ配置で描く。どのアイコンになるかは PC のファイルの関連付けで決まり、ブラウザーでは分からないため）。フォームコントロール（ボタン・チェックボックス・オプションボタン・リストボックス・コンボボックス・スピンボタン・スクロールバー・ラベル・グループボックス・テキストボックス）と ActiveX コントロール（MSForms の CommandButton・CheckBox・TextBox など。キャプション・値・色・フォントは保存されたコントロールのデータから読む）は Windows の見た目で描き、リンクするセルのあるものはそのセルの値（チェックの有無、選択した項目）を表示する。MSForms 以外の ActiveX コントロールは、保存されているその絵を描く。グラフは SVG で描く: 縦棒・横棒（集合・積み上げ・100%）、折れ線、面、円・ドーナツ、散布図・バブル、レーダーと、その組み合わせ（第 2 軸）。タイトル・凡例・軸（目盛り・軸ラベル・表示形式・最小値と最大値・反転）・目盛線・データラベル・系列と要素の色（色のスタイル、テーマの色）。系列の値は参照するセルの今の値から読む（実行で変わった値もグラフに出る。読めなければグラフのキャッシュ）。3-D のグラフは 2-D で描き、新しい種類（ウォーターフォール・ツリーマップなど）と等高線はタイトルを書いた枠にする。クリックすると、名前ボックスに名前を、数式バーに登録されたマクロを表示する。図形の描き方は xljs の印刷（`src/api/xlsx_shape.rs`）に合わせたもの。図形の形（既定の図形・ワードアートの定義とその評価）・色・アンカー・部品のリレーションの読み方は xljs と共用で、spreadsheet-core の `drawingml`（spreadsheet-core のモデルが書く描画の XML の木 `tree::Tree` を読む）にある。シートの表示（枠線・倍率・ウィンドウ枠・選択範囲）、テーブルのスタイル（独自のものも）とフィルターのボタン、標準のスタイルのフォントと配置は spreadsheet-core のモデルから読む。
* **`--drawings <ブック>`:** 図形・画像・コントロールをこのブックから読む。Excel 互換レイヤーが保存したブック（`ras run` の結果、デバッグ中のスナップショット）は、セル・書式・図形・コントロールを保つが、フォームコントロールの VML など spreadsheet-core が持たないものを落とすため、`ras run --view` とエディタは実行前のブックを指定する（互換レイヤーは図形を変更しない）。
* **条件付き書式・テーブル:** 条件付き書式は、セルの値・数式・上位／下位・平均より上／下・重複／一意・文字列・空白・エラー・日付（今日・今週・先月など）の規則の書式（塗りつぶし・文字の色・太字・斜体・下線・取り消し線・罫線・表示形式）、カラースケール、データバー、アイコン セットを、優先順位と「条件を満たす場合は停止」に従って描く（xljs の印刷の実装に合わせた。今日の日付はExcel 互換レイヤーの TODAY と同じ）。テーブルは、テーブルのスタイル（ブック自身のスタイル、または組み込みの淡色・中間・濃色を系統ごとに近似したもの）の塗りつぶし・太字・文字の色・罫線を、セル自身の書式の下に描く（見出し行・集計行・縞模様・最初と最後の列）。テーブルの見出しにはフィルターのボタン（ボタンを隠した列は除く。絞り込んでいる列は ▼）を描く（表示だけで、グリッドで絞り込めるのはシートのフィルター）。アイコン セットの矢印と四分円は Excel 2021 の形と色で、16 px の大きさでセルの左に描く（縦の配置が中央のセルでは縦の中央）。
* **ハイパーリンク・ズーム:** ハイパーリンク（セルのリンクと、アドレスを文字列で書いた `HYPERLINK` 関数）のセルは、クリックでリンク先に移動する（ブックの中の場所・名前は選択し、http・https・mailto はブラウザー（エディタでは VS Code）で開く。RAS on web では、ほかのブックへのリンクも別のタブで開く（§14.10.11）。ほかのリンクは開かない）。クリックしたままにするとセルを選択する。ステータスバーの右のズーム（10〜400%、Ctrl+ホイール）で拡大・縮小する。初めはファイルのシートのズーム（`zoomScale`）で表示し、変えたズームはシートごとにパネルが覚える（ファイルには書かない）。
* **描かないもの:** グラフの細部（近似曲線・誤差範囲・データテーブル・書式を変えた軸と目盛線・図形の効果）、メモの書式と常に表示する設定（メモはマウスを置いたときだけ出す）、スレッド形式のコメント（Excel が一緒に保存する古い形式のメモとして出す）、斜線、和暦の組み込みの表示形式（27〜29、36、50、51、54、57、58）。書式から CSS への変換（テーマの色、罫線の種類、列幅のピクセル数）は xljs の印刷（PDF 出力）の実装に合わせている。
* **エディタ:** VS Code 拡張は同じページをパネル（シートプレビュー）に表示する。「RAS: ブックをシートプレビューで表示」（エクスプローラーの `.xlsx` / `.xlsm` の右クリックにも出る）はブックのファイルを表示し、`build/` の下の実行結果のブックは、プロジェクトのブックとの差分を強調する。Excel のないデバッグ実行（§14.10.8）では、ブレークポイントやステップ実行で止まるたびに、そのときのブックを表示し、前回の停止から変わったセル（最初はファイルから変わったセル）を強調する（設定 `ras.debug.sheetView` を `off` にすると表示しない）。「RAS: シートプレビューを表示」は、シートのファイル（`objects/<コード名>.ras`。§12.2。`ThisWorkbook.ras` は対象外）で、プロジェクトのブックをそのシートで表示する（`ras book view --stdout --sheet <コード名>`）。エディターのタイトルバー・右クリックとエクスプローラーの右クリックに出す（どのファイルが対象かは拡張が `.ras` の変更を監視して、コンテキストキー `ras.sheetFiles` に保つ）。拡張は停止のたびに、デバッグ対象の `$rasBookSnapshot(<フォルダー>)` を評価して開いているブックを書き出させ、`ras book view --stdout`（図形は `--drawings` で読み込み元のブックから）の出力を表示する。プロジェクトのブックを表示しているときは、フォームのデザイナー（§14.11）と同じように、図形・コントロールの右クリック・リボンの図形の書式タブの「コードの表示」・右のペインのイベント・ダブルクリック（既定のイベント）から、そのイベントのハンドラーを開く・追加する。ActiveX コントロール（§12.2.1）はシートのファイルの `@on("<コントロール名>.<イベント>")` の関数（イベントは一覧から選ぶ）、図形・画像・グラフ・フォームコントロールはシートのファイルの `@on("<図形の名前>.Click")` の関数（§12.2.1。無ければ `function <名前>Click()` を足す）で、生成されるマクロ（`Sheet1.ボタン1_click`）を `ras book edit` の `macro` でブックに登録する。ほかのマクロが登録されていれば、それを開く（右クリックなどの「クリックイベントに関数を登録…」「クリックイベントの登録…」では、`@on` のハンドラーか、`objects/` と `src/` のファイルの関数から選べる。リスト・コンボ ボックスは「選択イベント」、スピン ボタン・スクロール バーは「変更イベント」と呼ぶ。登録された関数は「コードの表示」で開く）。ページの JSON は、オブジェクトに `activex`（MSForms の種類。それ以外の ActiveX コントロールは空）、`onAction`（マクロを登録できる）、`shapeId`（コントロールのシェイプ番号）を持つ。

**セルの編集（`ras book edit`、エディタのシートプレビュー）:** ブックのファイルを、Excel でセルを編集したときと同じ結果になるように書き換える。Excel のない環境でブックのデータを直す手段であり、エディタのシートプレビュー（上記）は同じ処理でセルを編集できる。

```sh
ras book edit Book.xlsm --sheet Sheet1 --set B2=100 --set "C2==B2*2"   # セルに入力する
ras book edit Book.xlsm --sheet Sheet1 --clear A1:C3                    # 数式と値をクリアする
ras book edit Book.xlsm --sheet Sheet1 --insert 3:4                     # 行を挿入する（B:C は列、B2:C3 はセル）
ras book edit Book.xlsm --sheet Sheet1 --delete B2:C3 --shift left      # セルを削除して左に詰める
ras book edit Book.xlsm --op '{"op":"copy","sheet":"Sheet1","from":"A1:B2","to":"D1"}'
```

* **編集:** `--op`（1 つの編集か、その配列の JSON。複数指定できる）と `--ops-file <ファイル>`（`-` で標準入力）で指定する。`--set` / `--clear` / `--insert` / `--delete` は下の表の短縮形で、この順に行い、その後に JSON の編集を行う。編集はシートを `sheet` で指定し（シート名・コード名・1 から始まる番号）、無ければ `--sheet`、それも無ければ最初のシート。ブックを省略すると `ras.toml` の `workbook`。

  | `op` | 引数 | 内容 |
  |---|---|---|
  | `set` | `range`、`text` | セルへの入力。`text` は Excel が入力を読むのと同じに読む（`=` で始まれば数式、数値・日付・時刻・パーセント・真偽値はその値。日付などは表示形式も付く）。範囲を指定すると全セルに同じ内容を入れ、数式の相対参照は先頭のセルからずらす（Ctrl+Enter）。`runs`（`[{"t": "赤い", "f": {...}}, {"t": "文字"}]`）を付けると、文字列の一部ごとに書式を設定する（リッチテキスト。Excel のセルの編集中に一部の文字を選んで書式を設定するのと同じ）。`f` はその部分のフォントで、`name`・`size`（pt）・`b`・`i`・`s`（取り消し線）（真偽値）・`u`（`single` / `double` / `singleAccounting` / `doubleAccounting`）・`color`（`"#RRGGBB"`）・`va`（`superscript` / `subscript`）。`f` の無い部分はセルのフォント。`t` をつないだものが `text` と一致し（先頭の `'` は除く）、入力した結果が文字列のセルだけに設定する（数式・数値などは普通に入力する）。`runs` の無い `set` は、セルを書式の無い文字列にする。短縮形は `--set B2=100` |
  | `values` | `at`、`rows`（文字列の配列の配列） | `at` を左上にして、行ごとの文字列をそれぞれ入力する（外部からの貼り付け） |
  | `clear` | `range` | 数式と値のクリア（書式は残す）。短縮形は `--clear` |
  | `insert` | `range`、`shift`（`down` / `right`） | `3:5` は行、`B:D` は列、`B2:C3` はセルを挿入し、そこにあったセルを下（`right` は右）へ動かす。短縮形は `--insert`（向きは `--shift`） |
  | `delete` | `range`、`shift`（`up` / `left`） | 行・列・セルを削除し、下（`left` は右）のセルを詰める。短縮形は `--delete` |
  | `copy` | `from`、`fromSheet`、`to` | コピーして貼り付ける（数式の相対参照をずらし、書式・結合セルも貼り付ける）。`to` が `from` の整数倍の大きさなら繰り返して貼り付ける |
  | `move` | `from`、`fromSheet`、`to` | 切り取って貼り付ける（移動したセルへの参照と名前の定義が付いていく） |
  | `fill` | `range`、`dir`（`down` / `right`） | 範囲の先頭の行（列）を残りにコピーする（Ctrl+D / Ctrl+R） |
  | `autofill` | `from`、`to` | フィルハンドル。`to` は `from` を上下左右のどれか一方向に延ばした範囲。2 つ以上の数値・日付は等差の連続データ（最小二乗の直線）、1 つの日付は 1 日ずつ、数字を含む文字列（`第1回`、`No.008`）は番号を進め、数式は相対参照をずらしてコピーし、それ以外は繰り返す。書式もコピーする |
  | `format` | `range`、`set` | 書式の設定。`set` のキー: `bold` / `italic` / `underline` / `strike` / `wrap`（真偽値）、`fontName`、`fontSize`（pt）、`color` / `fill`（`"#RRGGBB"`。`null` は自動・塗りつぶしなし）、`align`（`left` / `center` / `right` / `general`）、`valign`（`top` / `middle` / `bottom`）、`numberFormat`（表示形式のコード）、`border`（`all` / `outline` / `thick` / `top` / `bottom` / `left` / `right` / `diagonalDown`（＼）/ `diagonalUp`（／）/ `none`（斜め罫線も消す））、`style`（セルのスタイル: `Hyperlink` は Excel のハイパーリンク（組み込みの 8。スタイルに無ければ Excel と同じく、標準のフォントに下線とテーマのリンクの色を付けたフォントで足す）、`Normal` は標準に戻す）。書式の無いセルは、標準のスタイルの書式（フォント・配置）から変える（Excel と同じ）。行全体・列全体（`3:5`、`B:D`）にも設定できる |
  | `clearFormats` | `range` | 書式のクリア（結合も解除する） |
  | `size` | `range`（`B:D` か `3:5`）、`px` | 列の幅・行の高さ。グリッドが 100% で描くピクセル数で指定する（列は 8 px が 1 文字、行は 1 px が 0.75 pt）。Excel と同じく、0 は非表示にし、非表示の行・列に大きさを指定すると再表示する |
  | `fit` | `rows`（`[[行（0 から）, px], ...]`） | 高さを指定していない行を、フォントに合わせた高さにする（Excel と同じく `ht` だけを書き、`customHeight` は付けない）。高さを指定した行・非表示の行は変えない。シートプレビューは、フォント名・サイズを変える `format` と `clearFormats` に、ブラウザーで測った高さ（フォントの ascent と descent を整数のピクセルで足して 2 px）を付けて送る |
  | `fit` | `range`（`A:C` / `3:5`。セルの範囲なら `columns`） | 行の高さ・列の幅の自動調整（Excel の `AutoFit`）。`rows` を付けないとき、文字の幅と行の高さをフォントの名前と大きさから見積もる。列は一番幅の広い文字に合わせ、文字の無い列は変えない。行はセルのフォントの一番高いもの（折り返す文字はその行数倍）に合わせ、行の書式（無ければブックの既定のフォント）より低くはしない。高さを指定した行もその指定を外す（Excel と同じ）。結合したセルと非表示の行・列は除く |
  | `hide` | `range`（`B:D` か `3:5`）、`hidden` | 行・列の非表示と再表示 |
  | `merge` / `unmerge` | `range`、`across` | セルの結合（`across` は行ごと）と解除。結合すると、Excel と同じく左上のセルの内容だけが残る |
  | `pasteSpecial` | `from`、`fromSheet`、`to`、`paste`（`all` / `formulas` / `values` / `formats` / `allExceptBorders` / `columnWidths` / `formulasAndNumberFormats` / `valuesAndNumberFormats`）、`operation`（`none` / `add` / `subtract` / `multiply` / `divide`）、`skipBlanks`、`transpose` | 形式を選択して貼り付け（Excel 互換レイヤーの `PasteSpecial` と同じ）。`to` が `from` の整数倍の大きさなら繰り返す（`transpose` では左上のセルから 1 回）。数式は Excel と同じに貼り付ける: `transpose` では、`from` の中を指す参照は入れ替えた位置へ（行と列の `$` も入れ替える）、ほかの `$` の無い参照はセルからの位置の行と列を入れ替え、`$` のある参照はそのまま。`operation` で数式を貼り付けると、貼り付け先と結んだ数式（`=100+(B1*2)`、`=(C1*3)+(B1*2)`）にする |
  | `sort` | `range`、`by`（列の文字）と `desc`、または `keys`（`[{ "by": "B", "desc": true }, ...]`。64 個まで、先のものを優先）、`header`。キーに `fillColor`（`#RRGGBB` / `none`）・`fontColor`（`#RRGGBB` / `auto`）・`icon`（`{ "set": "3Arrows", "index": 1 }` / `none`）を付けると、値ではなく色・アイコンで並べ替える | 行の並べ替え。`range` が 1 つのセルなら、そのセルを含むフィルターの範囲、無ければアクティブセル領域を並べ替える。`header` を省略すると、先頭行が見出しかどうかを推定する。色・アイコンのキーは、それを表示しているセル（条件付き書式が付けた色・アイコンを含む）の行を上（`desc` なら下）に移し、ほかの行は順序を保つ（Excel と同じ） |
  | `filter` | `range`、または `off: true` | オートフィルターの設定（1 つのセルならアクティブセル領域）と解除 |
  | `filterBy` | `column`（列の文字）と、`values` と `blanks`、`criteria`（`[[演算子, 値], [演算子, 値]]`。演算子は `=` `<>` `>` `>=` `<` `<=`、値には `*` `?` を使える）と `and`（省略時 `true`）、`top` か `bottom`（件数）と `percent`、または `clear: true`。`table`（テーブルの名前）を付けると、そのテーブルのフィルター | フィルターの列の絞り込み（表示が `values` のどれかの行と `blanks` なら空のセルの行、1 つか 2 つの比較を満たす行、上位・下位の行を残す）と、その解除。ファイルには `filters` / `customFilters` / `top10` で書く（テーブルのものはテーブルの `autoFilter` に。テーブルの色・アイコンでの絞り込みは未対応） |
  | `macro` | `object`（オブジェクトの名前）か `shape`（フォームコントロールの VML のシェイプ番号。`_x0000_s1025` なら 1025）、`macro`（`Sheet1.button1Click`） | 図形・画像・グラフ・フォームコントロールへのマクロの登録（`OnAction`）。描画の `macro` 属性と、フォームコントロールではシートの `controlPr` の `macro` と VML の `x:FmlaMacro` に `[0]!<マクロ>` を書く。セルは変えない |
  | `freeze` | `at`（セル 1 つ）、または `off: true` | ウィンドウ枠の固定と解除。`at` の上の行と左の列を固定する（`A2` は先頭行、`B1` は先頭列、`A1` は固定しない）。シートの最初の `sheetView` の `pane` と `selection` を Excel と同じ形で書き換え、`topLeftCell` は A1 にする。セルは変えない |
  | `split` | `at`（セル 1 つ）、または `off: true` | ウィンドウの分割（固定しない。Excel の 表示 → 分割）と解除。表示している左上のセルから `at` の上の行と左の列で分割する。`pane` の `xSplit` / `ySplit`（見出しを含む左上からの 1/20 ポイント）を互換レイヤーの `Window.Split` と同じく求め、Excel と同じ形（`activePane`・`state` を書かない）で書く。ウィンドウ枠の固定は外す。セルは変えない |
  | `externalLink` | `action`（`break` / `change` / `update`）、`link`（リンク先のブック: `dump` の外部リンクのパスか、ファイル名）、`change` では `to`（新しいリンク先。ブックのフォルダーから） | ほかのブックへのリンクの解除・変更・値の更新（Excel の データ → リンクの編集）。互換レイヤーの `Workbook.BreakLink` / `ChangeLink` / `UpdateLink` と同じ（上の「外部リンク」）。数式が変わったセルと名前を書き換え、リンクのパートとその一覧（`externalReferences`）を書き換える。相対パスはブックのフォルダーから（`ras book edit` が編集するファイルのフォルダーを渡す） |
  | `table` | `range`、`header`（省略時 `true`）、`name` | テーブルの作成（Ctrl+T）。`range` が 1 つのセルなら、そのセルを含むフィルターの範囲、無ければアクティブセル領域。行全体・列全体は使っている範囲に絞る。`header` が `false` なら範囲の上にセルを挿入して（下へシフト）見出し「列1」「列2」… を入れる。見出しは Excel 2021 と同じく、空のセルは「列<n>」、前と同じもの（大文字と小文字を区別しない）は後ろに <n> を付け（<n> は両方で 1 つの番号: 1 から（後ろに付けるときは 2 以上）、名前を作るたびにその次。行のほかの見出しと重なる番号は飛ばす。`[q, , q, ]` は `[q, 列1, q2, 列3]`）、文字列でない見出し（数値・数式）は表示どおりの文字列にする。名前を省略すると「テーブル<n>」（ほかのテーブル・名前の定義と重ならないもの）。テーブルのパート（`xl/tables/table<n>.xml`、スタイル `TableStyleMedium2`）と、シートの `tableParts`・リレーションシップ・コンテンツの種類を足す。シートのフィルターが範囲と重なれば外す。ほかのテーブル・結合セルと重なる範囲は拒む |
  | `tableResize` | `table`（テーブルの名前）、`range` | テーブルのサイズ変更（`ListObject.Resize`）。見出しの行と始まりのセルは変えられない。足した列は見出しのセルの文字（空なら「列<n>」を書き込む）を名前にし、外した列は除く。テーブルの範囲とフィルターの範囲を変える。行を足すと、すべての行が同じ数式の列（集計列）は、その数式を足した行に続ける（Excel と同じ） |
  | `pivot` | `range`（左上のセル）、`source`（`Sheet1!A1:C9`、同じシートの `A1:C9`、1 つのセルならそのアクティブセル領域、テーブルや名前の定義の名前）、`name`（省略時は「ピボットテーブル<n>」）と、`pivotEdit` のキー | ピボットテーブルの作成（挿入 > ピボットテーブル）。ソースからピボットキャッシュを作り、spreadsheet-core のピボットテーブルのモデルで集計して、Excel（日本語版）と同じ配置・見出し（行ラベル・列ラベル・総計）・並び順（漢字は文字コード順、かなは五十音順）でセルに書く。ファイルには `pivotCacheDefinition` / `pivotCacheRecords` / `pivotTable` で書く。ほかのピボットテーブル・テーブルと重なる場所には置けない |
  | `pivotEdit` | `table`（ピボットテーブルの名前）と、`rows` / `columns` / `filters`（フィールドの名前の配列。`Σ 値` で複数の値の並ぶ位置）、`values`（フィールドの名前か `{field, function, name, format}` の配列。`function` は `sum`・`count`・`average`・`max`・`min`・`product`・`countNums`・`stdDev`・`stdDevp`・`var`・`varp`）、`show`（`{フィールド: [表示するアイテム] か null（すべて）}`）、`filter`（`{フィールド: アイテムか null（すべて）}`）、`subtotals`（`{フィールド: true か false}`）、`sort`（`{フィールド: "ascending"・"descending"・"manual"}`）、`grandTotals`（`true` / `false` か `{rows, columns}`）、`layout`（`compact`・`outline`・`tabular`）、`style`（`PivotStyleLight16` など。`""` でなし）、`rename`、`autoRefresh`（自動更新: ソースのセルが変わったら更新する）、`refreshOnLoad`（ファイルを開くときにデータを更新する）。`autoRefresh` と `refreshOnLoad` はピボットキャッシュの設定で、同じキャッシュのピボットテーブルすべてに効く | フィールドリストでの変更と、ピボットテーブル分析・デザインの設定。与えたキーだけを変えて、セルを並べ直す。`rows` などの配列に無くなったフィールドは外す。フィルターはピボットテーブルの上に置き、上に余地が無いときだけピボットテーブルを下へずらす（Excel と同じ） |
  | `pivotRefresh` | `table`（省略時はシートのすべて） | 更新（Alt+F5）。ソースを読み直してキャッシュを作り直し、そのキャッシュを使うピボットテーブルを並べ直す |
  | `pivotDelete` | `table` | ピボットテーブルの削除。セルを空にし、使われなくなったキャッシュも消す |
  | `link` | `range`、`url`（Web ページ・ファイル・`mailto:`）か `to`（ブック内の場所: `Sheet2!A1`、名前）、`display`、`tip`、または `off: true` | ハイパーリンクの挿入・置き換え（Ctrl+K）と削除。Excel と同じく、シートの `hyperlinks` の同じ範囲の `hyperlink` だけを置き換える（範囲と重なるだけのリンクは残す）。`off: true` は範囲のリンク（範囲を含むか範囲の中にあるもの。一部だけ重なるものは残す）を外す。`exact: true` を付けると、ちょうどその範囲のリンクだけを外す（複数の範囲を選んだときの削除: Excel はどれかの範囲の中にあるリンクだけを消す）（`url` はシートのリレーションシップに `TargetMode="External"` で書く。使われなくなったリレーションシップは消す）。セルの内容と書式は変えない（シートプレビューは表示文字列の入力と、Excel と同じくセルのスタイル「ハイパーリンク」（`format` の `style`）を別の編集で送り、リンクの削除では標準に戻す） |
  | `note` | `at`（セル 1 つ）、`text`、`author`、または `off: true` | メモ（コメント）の追加・編集・削除。シートのコメントのパートの `comment` を書き換え（無ければパートを作る）、新しいメモには VML 描画にメモの枠（非表示。Excel の「新しいメモ」と同じく 128 × 79 ピクセルで、次の列と 1 つ上の行（1 行目のセルは 1 行目）に 15 ピクセル入ったところから。アンカーはシートの列の幅と行の高さから）を足す（無ければ VML 描画とシートの `legacyDrawing` を作り、シェイプ番号はほかの VML 描画と重ならないブロックにする）。スレッド形式のコメントのあるセルは拒む（Excel で編集する） |
  | `shape` | `shape`（`rect`・`roundRect`・`ellipse`・`triangle`・`rtTriangle`・`diamond`・`parallelogram`・`trapezoid`・`pentagon`・`hexagon`・`octagon`・`rightArrow`・`leftArrow`・`upArrow`・`downArrow`・`star5`・`heart`・`smileyFace`・`wedgeRectCallout`・`wedgeRoundRectCallout`・`wedgeEllipseCallout`・`textBox`・`line`・`arrow`。省略時 `rect`。Excel の挿入 > 図形にあるほかの既定の図形（`flowChartProcess`・`snip1Rect`・`mathPlus`・`star12` など。`Shapes.AddShape` の 111 種類とそれより後の版のもの）の名前と、線のコネクタ `doubleArrow`（双方向矢印）・`elbowConnector`・`elbowArrow`・`elbowDoubleArrow`（カギ線）・`curvedConnector`・`curvedArrow`・`curvedDoubleArrow`（曲線）、縦書きのテキスト ボックス `verticalTextBox`（クリックで置くと 36 × 144）、フリーフォーム `freeform`（曲線・フリーフォーム・フリーハンド。`points` に描いた点 `[x, y]` を 2 つ以上、描いた範囲の左上からのピクセルで書き、`smooth: true` で点を通る曲線、`closed: true` で始点に戻って塗りつぶす閉じた図形。曲線の区間のある図形は、`object` の `paths` と同じ形の `paths`（1 つ）も書き、その形にする。名前は「フリーフォーム: 図形 1」など）も書ける）、位置（下の「オブジェクトの位置」）、`text`、`flipH` / `flipV`、`name`・`id`（名前とオブジェクトの番号。省略時は Excel と同じ。番号は描画に無いときだけ使う） | 図形・テキスト ボックス・直線・線矢印・コネクタの挿入（挿入 > 図形）。シートの描画のパートの末尾に、Excel が新しい図形に書くもの（`twoCellAnchor`、テーマの `accent1` の塗りつぶしと線、テキスト ボックスは白地に枠と左上の文字）を足す。シートに描画が無ければ、描画のパート（`xl/drawings/drawing<n>.xml`）・リレーションシップ・コンテンツの種類・シートの `<drawing>` を作る。名前は Excel と同じく「楕円 1」のように種類と番号（オブジェクトの番号 − 1。オブジェクトの番号は Excel と同じく、描画で空いている最小のもの）。`text` は 1 行が 1 段落。大きさを省略すると、Excel 2021 がクリックで置く大きさ: 96 × 96 ピクセル（二等辺三角形は 111.36 × 96、左右の矢印は 102.72 × 50.88、上下の矢印は 50.88 × 102.72、直線・線矢印・コネクタは 96 × 96 の対角線、テキスト ボックスは 144 × 36）。`flipH` / `flipV` は、右から左・下から上へ引いた線・コネクタ |
  | `picture` | `data`（base64。`data:` の URL でもよい）か `file`（パス）、位置、`name`・`id`（`shape` と同じ） | 画像（PNG・JPEG・GIF・BMP。形式はファイルの先頭のバイトで判断する）の挿入（挿入 > 画像）。画像を `xl/media/image<n>.<拡張子>` に置き、描画のリレーションシップと拡張子のコンテンツの種類を足し、Excel と同じく「セルに合わせて移動するがサイズ変更はしない」（`editAs="oneCell"`）、縦横比を固定した「図 <n>」として描画に足す。大きさを省略すると、Excel と同じく画像の解像度（PNG の pHYs、JPEG の JFIF、BMP。無ければ・GIF は 96 dpi）で 96 dpi のピクセル数に直した大きさ（片方だけ指定すると縦横比を保つ）。64 MB まで |
  | `object` | `name`（オブジェクトの名前）か `shape`（フォームコントロールのシェイプ番号。`_x0000_s1025` なら 1025）と、位置（移動・サイズの変更）・`rename`（新しい名前。シートのほかのオブジェクトと重ならないもの。ActiveX コントロールは VBA の名前になるので、文字で始まる英数字と `_`。VML だけのフォームコントロールは Excel 2010 以降の形に書き直して名前を付ける）・`text`（図形の文字）・`textAnchor`（文字の垂直方向の配置。`t` 上揃え・`ctr` 上下中央揃え・`b` 下揃え）・`textWrap`（図形内でテキストを折り返すか）・`textOverflow`（テキストを図形からはみ出して表示するか。横・縦の両方。片方だけは `horzOverflow`（`overflow` / `clip`）・`vertOverflow`（`overflow` / `clip` / `ellipsis`））・`textAutoFit`（テキストに合わせて図形のサイズを調整するか）・`inset`（文字の余白。`{"left": 7.2, "top": 3.6, "right": 7.2, "bottom": 3.6}` のうち変えるもの。ポイント）・`fill`（`"#RRGGBB"`、`null` は塗りつぶしなし）・`line`（線の色。`null` は線なし）・`lineWidth`（線の太さ。ポイント）・`shadow`（影（外側）。`color`・`transparency`（%）・`blur`（ぼかし。ポイント）・`angle`（°）・`distance`（ポイント）のうち変えるもの。`null` はなし）・`glow`（光彩。`color`・`transparency`・`size`（ポイント））・`reflection`（反射。`transparency`・`size`（%）・`blur`・`distance`）・`placement`（オブジェクトの位置関係。`twoCell` セルに合わせて移動やサイズ変更をする・`oneCell` セルに合わせて移動するがサイズ変更はしない・`absolute` セルに合わせて移動やサイズ変更をしない）・`print`（オブジェクトを印刷する）・`locked`（ロック）・`lockText`（テキストをロックする。図形だけ）・`rotation`（右回りの角度）・`flipH` / `flipV`（反転）・`crop`（画像のトリミング。画像の幅・高さに対する %（`{"left": 10, "top": 0, "right": 25, "bottom": 0}` のうち変えるもの）。`null` は解除。枠の大きさは変えないので、画像の縮尺を保つには `width`・`height` も指定する。`blipFill` の `srcRect` に書く）・`adjust`（既定の図形の調整値。`{"adj": 25000}` のように名前と値）・`paths`（フリーフォーム（`custGeom`）の頂点の編集。図形のパスと同じ数の `{"w": 幅, "h": 高さ, "c": [["M", x, y], ["L", x, y], ["C", x1, y1, x2, y2, x, y], ["Z"]]}`。ピクセル。それぞれ元のパスの塗りつぶし・線の有無を保ち、ガイド・ハンドル・結合点はなくなる。位置・大きさと一緒に指定する）・`order`（`front` 最前面へ・`forward` 前面へ・`backward` 背面へ・`back` 最背面へ。コントロールは描画の中の写しの順を変える）・`hidden`（非表示。図形は `cNvPr` の `hidden`、コントロールは VML の `visibility:hidden`）・`macro`（登録するマクロ。書いたとおりに入れる。空の文字列か `null` でなし）・`delete: true`（削除）のいくつか。`name` の代わりに `id`（描画のオブジェクトの番号）でも指定できる。`id` ではグループの中の図形も指定でき、移動・サイズの変更・`text`・`rename`・`hidden`・`macro`・書式と回転・はみ出し・`delete` ができる（位置関係・印刷・ロック・重なり順・代替テキストは拒む。グループに対して行う） | 描画のオブジェクト（図形・画像・グラフ・グループ。`mc:AlternateContent` で包まれたものは全体）の変更と削除。移動はアンカー（`from`・`to`、`pos`・`ext`）と図形の `xfrm` を書き換え、大きさを省略すると今の大きさを保つ。文字は図形（`sp`）だけで、最初の段落の段落と文字の書式を保って段落を置き換える。垂直方向の配置・折り返し・余白・はみ出し・サイズの調整は図形（`sp`）の `bodyPr` の `anchor`・`wrap`（`square` / `none`）・`lIns`・`tIns`・`rIns`・`bIns`（EMU）・`horzOverflow`・`vertOverflow`・子の `a:spAutoFit`（ほかの自動調整 `normAutofit`・`noAutofit` は消す）に書く（文字のない図形には、中央揃えの空の `txBody` を作る）。塗りつぶし・線は図形の `spPr` に、スキーマの順（形状の後に塗りつぶし、その後に `ln`）で書き、図形のスタイル（`style`）より優先させる（塗りつぶしは図形と画像、線は図形・線・画像。線の色と太さは別々に変えられ、矢印などの `ln` のほかの子は残す）。位置関係はアンカーの `editAs`（`twoCell` は属性を消す。`oneCellAnchor`・`absoluteAnchor` は今の位置の `twoCellAnchor` に書き直す）、印刷とロックは `clientData` の `fPrintsWithSheet`・`fLocksWithSheet`（オフは `"0"`、オンは属性を消す）、テキストのロックは図形（`sp`）の `fLocksText` に書く。Excel と同じく、列の幅・行の高さが変わる編集（非表示・再表示、フィルターも）の後は、`editAs="oneCell"` のオブジェクトは大きさを、`absolute` のオブジェクトは位置と大きさを保つようにアンカーを書き直す（行・列の挿入と削除では、`twoCell` は移動と伸縮、`oneCell` は移動だけ、`absolute` はそのまま）。効果は `spPr` の `effectLst`（なければ塗りつぶし・線の後に作る）の `outerShdw`（`blurRad`・`dist`・`dir`、色の `alpha`）・`glow`（`rad`）・`reflection`（`stA`・`endPos`・`blurRad`・`dist`）に書き、指定しない値は今の値（新しく付けるときは Excel の最初のスタイル: 影は外側 オフセット: 右下、光彩は 5 pt のアクセント 1、反射は 反射 (弱): 接触）にする。`null` はその効果を消す（空の `effectLst` は残し、図形のスタイルの効果より優先させる）。ほかの効果（内側の影など）は残す。`gradient`（塗りつぶし (グラデーション)。`stops`: `[[位置 0〜100（%）, "#RRGGBB"], …]` の 2〜10 個と、線形なら `angle`（度。左から右が 0 で時計回り）、中心からなら `path`: `circle`（放射）・`rect`（四角）・`shape`（パス））は `gradFill`（`rotWithShape="1"`、線形は `scaled="1"`、中心からは `fillToRect` を 50%）で書き、単色の `fill` で置き換わる。`lineDash`（実線/点線: `solid`・`sysDot`（丸点線）・`sysDash`（角点線）・`dash`・`dashDot`・`lgDash`・`lgDashDot`・`lgDashDotDot`）は `ln` の `prstDash`。`softEdge`（ぼかしのサイズ。ポイント、`null` でなし）は `effectLst` の `softEdge`。`bevel`（3-D 書式の面取り: 上。`{type, width, height}`。`type` は `circle`・`relaxedInset`・`cross`・`coolSlant`・`angle`・`softRound`・`convex`・`slope`・`divot`・`riblet`・`hardEdge`・`artDeco`、幅・高さはポイントで省略すると 6。`null` でなし）は `sp3d` の `bevelT` で、`scene3d` が無ければ Excel と同じ正投影・3 点照明を足す（面取りを消すと、回転の無い `scene3d` も消す）。図形の文字の `font`（`name`・`size`・`bold`・`italic`・`underline`・`color`）はすべての段落の文字（文字の無い図形は段落の終わり）の `rPr` に書く。`effectDag` の図形とグループは拒む。回転と反転は `xfrm` の `rot`・`flipH`・`flipV`（0°・反転なしは属性を消す）。調整値は `prstGeom` の `avLst` に `<a:gd name="adj" fmla="val 25000"/>` として書く（指定した名前のものを置き換え、ほかの調整値は残す。`avLst` がなければ作る。既定の図形でない図形・画像・グループ・グラフは拒む）。Excel と同じく、45°〜135°・225°〜315° に回転したオブジェクトのアンカーは、オブジェクトの箱を中心で 90° 回した箱（幅と高さを入れ替えたもの）にする（`xfrm` は回す前の箱）。重なり順は描画の中の順で、オブジェクトの要素を移す。削除は、オブジェクトだけが使っていたリレーションシップと、どこからも参照されなくなったパート（画像、グラフとそのスタイル・色のパート）とそのコンテンツの種類も消す。グラフの書式・回転、グループの塗りつぶし・線、線の塗りつぶしは拒む。フォームコントロールは、移動・サイズの変更・削除と、`text`（ボタン・チェック ボックス・オプション ボタン・ラベル・グループ ボックスの文字）・`link`（リンクするセル。`null` か空でリンクをやめる）・`items`（リスト・コンボ ボックスの入力範囲）・`checked`（チェック ボックス・オプション ボタン）・`selected`（リスト・コンボ ボックスで選択している項目の番号。0 はなし。入力範囲のセルの数まで）・`value`・`min`・`max`・`step`（スピン ボタン・スクロール バー）・`page`（スクロール バー）の変更と、ボタンの `font`（`name`・`size`・`bold`・`italic`・`underline`・`strike`）・`foreColor`（文字の色。`null` は自動）・`textAlign`（横位置。`left`・`center`・`right`・`justify`・`distributed`）・`textVAlign`（縦位置。`top`・`center`・`bottom`・`justify`・`distributed`）・`inset`（余白。ポイント）・`insetAuto`（余白を自動に）、文字のあるもの（ボタン・チェック ボックス・オプション ボタン・ラベル・グループ ボックス）の `lockText`（文字列のロック）、すべてのフォームコントロールの `placement`・`print`・`locked`・`altText`（代替テキスト）の変更ができる（塗りつぶし・回転などは拒む。種類に無い設定も拒む）。ボタンのフォントと配置は VML のテキスト ボックス（1 行に 1 つの `div` の `text-align` と、`font` の `face`・`size`（1/20 ポイント）・`color` と `b`・`i`・`u`・`s`）と `x:TextHAlign`・`x:TextVAlign`、プロパティのパートの `textHAlign`・`textVAlign`、描画の中の写しの段落の `algn`・文字の `rPr`（`sz`・`b`・`i`・`u`・`strike`・`solidFill`・`latin`・`ea`）・`bodyPr` の `anchor` に、余白は VML の `v:textbox` の `inset`（ポイント）とシェイプの `o:insetmode`（`custom` / `auto`）、写しの `bodyPr` の `lIns`・`tIns`・`rIns`・`bIns` に書く。文字列のロックは VML の `x:LockText`（オフは `False`）・プロパティのパートの `lockText`（オンは `"1"`）・写しの `fLocksText` に、位置関係・印刷・ロック・代替テキストは ActiveX コントロールと同じくシートの `controlPr` と VML に書き、写しのアンカーの `editAs`・`clientData` の `fPrintsWithSheet`・`fLocksWithSheet` にも書く。設定は VML の `x:ClientData`（`FmlaLink`・`FmlaRange`・`Checked`・`Sel`・`Val`・`Min`・`Max`・`Inc`・`Page`）とプロパティのパート（`fmlaLink`・`fmlaRange`・`checked="Checked"`・`sel`・`val`・`min`・`max`・`inc`・`page`）の両方に書き、文字は VML のテキスト ボックス（1 行に 1 つの `div`。最初の段落の書式とフォントを保つ）と描画の中の写しに書く。最小値 ≦ 最大値でなければ拒み、範囲を変えて今の値が外れれば範囲に収める（指定した現在値が外れていれば拒む）。リンクするセルのあるチェック ボックスの状態（`TRUE` / `FALSE`）、リスト・コンボ ボックスで選択している項目の番号、スピン ボタン・スクロール バーの値は、Excel でコントロールを操作したときと同じく、リンクするセルにも入力する（セルの値がコントロールの表示になるため）。ActiveX コントロール（Microsoft Forms 2.0 のもの）も、移動・サイズの変更・削除と、`text`（`Caption`。テキスト・リスト・コンボ ボックスは `Value`）・`checked`（チェック ボックス・オプション ボタン・トグル ボタンの `Value`）・`link`（`LinkedCell`）・`items`（リスト・コンボ ボックスの `ListFillRange`）・`value`・`min`・`max`・`step`（スピン ボタン・スクロール バーの `Position`・`Min`・`Max`・`SmallChange`）・`page`（スクロール バーの `LargeChange`）の変更と、プロパティ（Microsoft Forms）の `font`（`name`・`size`（ポイント）・`bold`・`italic`・`underline`・`strike` のうち変えるもの。スピン ボタン・スクロール バーにはない）・`foreColor`（文字の色）・`backColor`（背景の色。どちらも `"#RRGGBB"`、`null` は種類の既定の色）・`backStyle`（`opaque` 不透明・`transparent` 透明）・`enabled`・`wordWrap`（リスト・コンボ ボックスにはない）・`autoSize`（リスト ボックスにはない）、シートでの設定の `placement`・`print`・`locked`・`altText`（代替テキスト。空で消す）の変更ができる。位置は VML のシェイプ（`ObjectType="Pict"`）・`<controls>`・写しのアンカーと、コントロールのデータの大きさ（HIMETRIC）を書き換える。`Caption` などはコントロールのデータ（`xl/activeX/activeX<n>.bin` の MS-OFORMS のストリーム。そのレコードを読み取れる形のときだけ。レコードの後ろの画像・フォントはそのまま）か、パートの `ax:ocxPr`（`persistPropertyBag`）に書き、`LinkedCell`・`ListFillRange` はシートの `controlPr` の `linkedCell`・`listFillRange` に書く。フォントはデータのレコードの後ろ（画像の後）の `TextProps` の `FontName`・`FontHeight`（twip）・`FontEffects`（太字 1・斜体 2・下線 4・取り消し線 8。`FontWeight` があれば 700 / 400 も）に、`ForeColor`・`BackColor` は OLE_COLOR（`0x00BBGGRR`。既定は Excel がシートに置くものと同じく、テキスト・リスト・コンボ ボックス・チェック ボックス・オプション ボタン・ラベルがウィンドウの色、ほか（コマンド ボタン・トグル ボタン・スピン ボタン・スクロール バー）がボタンの色のシステム カラー）で、`BackStyle`・`Enabled`・`WordWrap`・`AutoSize` は `VariousPropertyBits` のビットに書く（`persistPropertyBag` のものは拒む）。位置関係はシートの `controlPr` の `anchor` の `moveWithCells`・`sizeWithCells`、VML の `x:MoveWithCells`・`x:SizeWithCells`（移動・サイズ変更しないときにある）、写しのアンカーの `editAs` に、印刷とロックは `controlPr` の `print`・`locked`（オフは `"0"`）と VML の `x:PrintObject`・`x:Locked`（オフは `False`）に、代替テキストは `controlPr` の `altText` に書く。`persistStorage` のコントロールのデータは変えない（拒む）。リンクするセルがあれば、状態・テキスト・リスト・コンボ ボックスの値・スピン ボタン・スクロール バーの値をセルにも入力する。削除は、コントロールのパートとデータ、コントロールの代わりの画像（`controlPr` の `r:id`、VML の `v:imagedata`。ほかから使われていないもの）も消す。コントロールの代わりの画像（Excel が ActiveX を使えないときに見せるもの）は描き直さない。名前の変更（VBA のコードが名前で参照する）はしない。グループの中の図形の移動はグループの中の座標（グループの `chOff`・`chExt` から求めたもの）で `xfrm` に書き、グループの外に出れば、Excel と同じく、それを含むグループの `chOff`・`chExt`・`off`・`ext` と、いちばん外のグループのアンカーを広げる。グループの中の図形の削除は、それが最後の図形だったグループも（いちばん外のグループならアンカーごと）消す。埋め込みオブジェクトは拒む（Excel で行う）。同じ名前のオブジェクトが複数あれば最初のもの（ほかは `find` で選ぶ）。変更は、位置と文字、書式と回転、重なり順の順に行う |
  | `duplicate` | `name` か `find`（下）、位置（省略時は元の 12 ポイント右下）、`rename` | 図形・画像・線・グループの複製（Excel の 複製 / `Shape.Duplicate`）。写しを描画の最後（最前面）に足す。オブジェクトの番号は Excel と同じく空いている最小のもの（グループの中の図形も。写しの中の図形をつなぐコネクタはつなぎ直す）。名前は Excel と同じく、Excel が付けた名前（「正方形/長方形 1」）なら種類と写しの番号（「正方形/長方形 4」）、それ以外はそのまま（同じ名前のものができる）。`rename` で名前を指定する。コントロール・グラフ・SmartArt は拒む（Excel で行う） |
  | `find`（`object`・`duplicate`） | `name`、`text`、`at`、`in`、`nth` | 名前の代わりに、見えるものでオブジェクトを選ぶ（報告書の写した図形のように、名前が同じものがあるとき）。`name`: 名前（大文字・小文字は区別しない）、`text`: 図形の文字・コントロールの文字に含まれる文字列、`at`: 左上の角があるセル、`in`: 左上の角があるセルの範囲、`nth`: 合うものの何個目か（描画の順。1 から）。指定したものすべてに合うものを、その編集の前の状態のブックから探す。合うものが無ければエラー、複数あって `nth` が無ければ、合うもの（名前・左上のセル・文字）を挙げてエラー。グループの中の図形は選べない |
  | `control` | `control`（`button`・`checkBox`・`optionButton`・`label`・`groupBox`・`listBox`・`comboBox`・`spinner`・`scrollBar`。省略時 `button`）、位置、`text`（表示する文字。省略時は名前）、`macro`（`Module1.run`）、`link`（リンクするセル。`$B$2`、`Sheet2!$A$1`）、`items`（リスト・コンボ ボックスの項目の範囲）、`checked`、`value`・`min`・`max`・`step`・`page`（スピン ボタン・スクロール バー。0〜30000）、`horizontal`（横のスクロール バー）、`font`（文字のフォント。`{"name": "Yu Gothic UI", "size": 10}`。省略時はブックの言語のシステムの UI フォントの 10pt。日本語のブックは Yu Gothic UI 10pt、ほかは Segoe UI 10pt（Excel 自身の ＭＳ Ｐゴシック / Calibri 11pt ではない）。ブックの言語は、スタイルの先頭のフォント（ブックの標準のフォント）が日本語の書体か文字セット 128 なら日本語とする。コメント（`note`）のフォントも同じく MS P ゴシック 9pt か Tahoma 9pt）、`name`・`shape`（名前とシェイプ番号。省略時は Excel と同じ。番号はシートで空いているときだけ使う） | フォームコントロールの挿入（開発 > 挿入 > フォーム コントロール）。文字のあるもの（ボタン・チェック ボックス・オプション ボタン・ラベル・グループ ボックス）は、VML のテキスト ボックスの `font` の `face`・`size`（1/20 ポイント）と描画の中の写しの `rPr` の `sz`・`latin`・`ea` を `font` にする。シートプレビューで挿入するコントロールは、フォーム デザイナーと同じくシステムの UI フォント（Windows の SystemFonts.MenuFont、日本語の Windows 10 以降なら Yu Gothic UI）の 10pt にする。コントロールは、シートの VML の描画のシェイプ（`x:ClientData`）と、Excel 2010 以降が保存するシートの `<controls>` の項目・プロパティのパート（`xl/ctrlProps/ctrlProp<n>.xml`）・描画の中の隠れた写し（`a14:compatExt`）に分かれて保存される。新しいコントロールは 4 か所すべて（Excel 2010 以降と同じ形）に書く。VML だけで書かれたシート（Excel 2007・XlsxWriter が書く形）のコントロールは、そのシートのコントロールを挿入・変更・削除するとき同じ形に書き直す（名前は Excel が保存のとき付ける英語の「Button 1」「Check Box 3」…）。Excel 2021 は、何を変えたかによらず、保存のたびにシートのコントロールをこの形で書く。VML の描画が無ければ、ほかの VML と重ならないシェイプ番号のブロックで作り、シートの `<legacyDrawing>` を足す。シェイプ番号は VML の描画の最後のブロックで、ほかのシェイプ・コントロール・描画のオブジェクトの後の番号。名前は Excel と同じく「ボタン 1」「チェック 2」…（種類とシェイプ番号のブロック内の番号）。大きさを省略すると、Excel がクリックで置く大きさ。スピン ボタンの最大値の既定は Excel と同じく 30000（スクロール バーは 100）、ボタン・ラベル・スピン ボタンはセルに合わせて移動とサイズ変更をする。リンクするセルがあれば、チェック ボックスの `checked`・スピン ボタンとスクロール バーの `value` をそのセルにも入力する（コントロールはセルの値を表示するため）。移動（`object` の位置）は、VML の `x:Anchor` と `style`、`<controls>` のアンカー、写しのアンカーを揃えて書き換え、削除（`object` の `delete`）は、VML のシェイプ、`<controls>` の項目（最後の 1 つなら `<controls>` ごと）、プロパティのパートとそのリレーションシップ・コンテンツの種類、写しを消す |
  | `activeX` | `control`（`commandButton`・`comboBox`・`checkBox`・`listBox`・`textBox`・`scrollBar`・`spinButton`・`optionButton`・`label`・`toggleButton`。省略時 `commandButton`）、位置、`name`（コントロールの名前。文字で始まる、文字・数字・`_` の 40 文字まで。省略時は Excel と同じく `CommandButton1` など、種類の名前とシートのどのオブジェクトの名前とも重ならない番号）、`text`（`Caption`。省略時は名前。テキスト ボックス・コンボ ボックスでは `Value`。リスト ボックス・スクロール バー・スピン ボタンには指定できない）、`font`（`name`・`size`（ポイント）と、省略できる `charset`（文字セット。省略時は日本語のブックなら Shift_JIS の 128、ほかは 0）。省略時は日本語のブックなら Yu Gothic UI 10pt、ほかは Segoe UI 10pt。スピン ボタン・スクロール バーでは使わない） | ActiveX コントロール（Microsoft Forms 2.0）の挿入（開発 > 挿入 > ActiveX コントロール）。Excel 2010 以降がシートに置いたコントロールを保存する形で書く: コントロールのパート（`xl/activeX/activeX<n>.xml`。`ax:classid` はその種類の CLSID、`ax:persistence="persistStreamInit"`）、そのリレーションシップ（`activeXControlBinary`）の先のデータ（`activeX<n>.bin`。CLSID の後に MS-OFORMS のコントロールのストリーム: `CommandButton`・`MorphData`・`Label`・`SpinButton`・`ScrollBar` のレコード。`VariousPropertyBits` と、`MorphData` の `DisplayStyle`・色・コンボ ボックスとリスト ボックスの設定は新しいコントロールのもの（`ras-form` が新しいコントロールに書くものと同じ）。`Caption`（チェック ボックス・オプション ボタン・トグル ボタンは `Value` を `0` にする）と大きさ（HIMETRIC）を書き、`TextProps` のあるものは `font`、省略時はフォーム デザイナーと同じくシステムの UI フォントの 10pt（日本語のブックは Yu Gothic UI、ほかは Segoe UI。VBA のエディターが書く MS UI Gothic 9pt だと、Excel 365 ではクリックしたときにシートのほかの文字と書体が変わって見えるため）。シートプレビューで挿入するものも 10pt（VS Code ではシステムの UI フォント、プレイグラウンドでは Yu Gothic UI））、コンテンツの種類（パートは `application/vnd.ms-office.activeX+xml` の `Override`、データは拡張子 `bin` の `Default` が無ければ `application/vnd.ms-office.activeX` の `Default`、`bin` が VBA プロジェクトのものなら `Override`）、シートの `<controls>` の項目（`mc:AlternateContent` の `Requires="x14"` に `controlPr`（`defaultSize="0" autoLine="0" autoPict="0"`）とアンカー（`moveWithCells="1"`）、`mc:Fallback` に Excel 2007 が読む `control`。`<controls>` が無ければスキーマの位置に作る。`<controls>` が `mc:AlternateContent` の中にあり、その `mc:Fallback` にも `<controls>` があれば、そちらにも足す）とそのリレーションシップ（`control`）、VML の描画のシェイプ（`ObjectType="Pict"`、`id` はコントロールの名前、`o:spid` はシェイプ番号、`x:SizeWithCells`・`x:CF`・`x:AutoPict`。VML の描画とシェイプ番号はフォームコントロールと同じ）。描画の中の隠れた写しと、コントロールの代わりの画像（`controlPr` の `r:id`、VML の `v:imagedata`）は書かない。大きさを省略したときは、コマンド ボタン・トグル ボタンが 96 × 32 px、リスト ボックスが 96 × 72 px、スクロール バーが 17 × 96 px、スピン ボタンが 17 × 32 px、ほかは 96 × 24 px。挿入したコントロールは、既存の ActiveX コントロールと同じく `object` で移動・サイズの変更・削除・プロパティの変更ができ、グリッドに描かれ（`activex` に種類）、コンパイラのコントロールの一覧（§12.2.1）にも入る。同じ名前のオブジェクトがシートにあれば拒む |
  | `sheet` | `action`（`add`・`copy`・`remove`・`rename`）、`sheet`（`add` では新しいシートをその後ろに置くシート、ほかは対象のシート）、`name`（見出しの名前。`add`・`rename`。`copy` で省略すると `<元の名前> (2)`）、`codeName`（`add`・`copy` のコード名。省略時は空いている最初の `Sheet<番号>`） | シートの挿入・コピーを作成・削除・名前の変更（シート見出しの右クリック）。ブックのファイルの書き換えは `ras sheet`（§14.16）と同じもの（数式・名前の定義の参照も書き換える）で、`objects/` のファイルは変えない |
  | `tabColor` | `color`（`"#RRGGBB"`。`null` は色なし） | シート見出しの色。シートの `sheetPr` の `tabColor`（`rgb="FFRRGGBB"`）を書き換える（`sheetPr` が無ければ作る） |
  | `conditional` | `range`（空白・`,` で区切って複数の範囲。`clear` では省略するとシート全体）、`type`、種類ごとの設定、`format`、`stop`、`clear` | 条件付き書式（ホーム > 条件付き書式）。`type`: `cellIs`（`operator`: `between`・`notBetween`・`equal`・`notEqual`・`greaterThan`・`lessThan`・`greaterThanOrEqual`・`lessThanOrEqual`。`values` に値を 1 つ（`between`・`notBetween` は 2 つ）。Excel のダイアログと同じく、`=` で始まれば数式、数値はそのまま、ほかは文字列）、`expression`（`formula`）、`containsText`・`notContainsText`・`beginsWith`・`endsWith`（`text`）、`containsBlanks`・`notContainsBlanks`・`containsErrors`・`notContainsErrors`、`duplicateValues`・`uniqueValues`、`top10`（`rank`（既定 10）・`bottom`・`percent`）、`aboveAverage`（`below`・`equal`・`stdDev`（標準偏差 1〜3 つ分上（`below` で下）））、`timePeriod`（`period`: `today`・`yesterday`・`tomorrow`・`last7Days`・`thisWeek`・`lastWeek`・`nextWeek`・`thisMonth`・`lastMonth`・`nextMonth`）、`dataBar`（`colors` に 1 色。`solid`: 塗りつぶし (単色)（既定はグラデーション）、`barBorder`: 枠線の色（`false` で枠線なし。省略するとグラデーションは棒と同じ色の枠線、単色は枠線なし）、`direction`: 棒の方向（`context`・`leftToRight`・`rightToLeft`）、負の値と軸の設定（`negativeFill`・`negativeBorder`: 負の値のバーの塗りつぶし・枠線の色（既定は赤）、`negativeFillSame`・`negativeBorderSame`: 正の値のバーと同じ色、`axis`: 軸（`automatic`・`middle`・`none`）、`axisColor`: 軸の色（既定は黒）））、`colorScale`（`colors` に最小・(中間（50 百分位）・)最大の 2〜3 色）、`iconSet`（`icons`: アイコン セット `3Arrows`・`3TrafficLights1`・`4Rating`・`5Quarters` など Excel 2007 の 17 種類と、Excel 2010 の `3Stars`・`3Triangles`・`5Boxes`、`reverse`・`iconOnly`。`customIcons`: `[["3Stars", 2], ["NoIcons", 0], …]` で小さい値の側から 1 つずつ選んだアイコン（セットの数と同じ個数。`NoIcons` はアイコンなし）を、Excel 2010 の `x14:iconSet custom="1"` と `x14:cfIcon` で書く）。データ バー（`barOnly`: 棒のみ表示）・カラー スケール・アイコン セットのしきい値は `thresholds`（`[{ "type": "num", "value": 10, "gte": true }, ...]`。`type`: `auto`（データ バーの自動）・`min`（最小値）・`max`（最大値）・`num`（数値）・`percent`（パーセント）・`percentile`（百分位）・`formula`（数式）。`value` は数値か `=` で始まる数式（パーセント・百分位は 0〜100）。データ バーは最小値・最大値の 2 つ、カラー スケールは色と同じ数（間は `min`・`max` 以外）、アイコン セットはアイコンの数だけ最も小さいアイコンから（最初は最も小さいアイコンの始まり。`gte`: false で「>」）。省略すると Excel の既定（データ バーは自動、カラー スケールは最小値・最大値、中間点は 50 百分位、アイコンはパーセントの等分））。`format`（データ バー・カラー スケール・アイコン セット以外では必須。Excel のルールの「セルの書式設定」と同じく、指定しない項目はセルの書式のまま）: `numberFormat`（表示形式のコード）、`color`（フォントの色）・`fill`（背景色）（`"#RRGGBB"`）、`bold`・`italic`・`strike`（`true`、`false` はセルの書式から外す）、`underline`（`single`・`double`・`singleAccounting`・`doubleAccounting`・`none`。`true` は `single`）、`pattern`（パターンの種類: `darkGray`・`mediumGray`・`lightGray`・`gray125`・`gray0625`・`darkHorizontal`・`darkVertical`・`darkDown`・`darkUp`・`darkGrid`・`darkTrellis`・`lightHorizontal`・`lightVertical`・`lightDown`・`lightUp`・`lightGrid`・`lightTrellis`）・`patternColor`（パターンの色）、`borders`（辺ごとの罫線 `{ "left": { "style": "thin", "color": "#RRGGBB" }, "bottom": "dashed", ... }`。辺は `left`・`right`・`top`・`bottom`、線は `thin`・`hair`・`dotted`・`dashDotDot`・`dashDot`・`dashed`、色を省くと自動）、`border`（`"#RRGGBB"`: 四辺の細線）。ルールの書式は `conditionalRules` の一覧でも同じキーで返す。Excel と同じく、シートの `<conditionalFormatting>` に `cfRule`（優先順位 1。既存のルールは 1 つずつ下げる）を、書式を `xl/styles.xml` の `<dxfs>` に足す。文字列・空白・エラー・日付のルールには Excel が書く数式（範囲の左上のセルを参照）も書く。データ バーは Excel 2010 以降と同じく、見た目（塗りつぶし・枠線・自動・棒の方向・負の値と軸）をシートの `extLst` に `x14:cfRule` として書き、`x14:id` で結ぶ。Excel 2010 のアイコン セット（星・三角形・ボックス）は `extLst` にだけ書く。`"clear": true` は「ルールのクリア」: 範囲のセルをルールの範囲（`sqref`。`extLst` の Excel 2010 のルールの `xm:sqref` も）から除き、セルが残らないルールは削除する |
  | `conditionalRules` | `rules`（ルールの配列。優先順位の高い順） | 条件付き書式ルールの管理。シートのルールを `rules` の順に並べ直し（優先順位 1, 2, …）、`rules` に無いルールは削除する。各要素: `id`（今あるルール。グリッドのデータの `condRules` が優先順位の順に持つ `m<n>`（シートの `cfRule` の順番）か `x<n>`（`extLst` の Excel 2010 だけのルール））、`range`（適用先を変える）、`stop`（条件を満たす場合は停止）、`type` と `conditional` と同じ設定（ルールを書き換える。`id` が無ければ新しいルールで、`range` が要る）。残すルールは元の XML のまま（`priority`・`stopIfTrue`・`sqref` だけを書き換え）で、ルールごとに `<conditionalFormatting>` を書く。`extLst` にあるルールの半分（データ バーなど）と Excel 2010 だけのルールは、`xm:sqref` と `priority` を合わせて書き換え、元のルールを削除すると一緒に消す |
  | `name` | `name`、`ref`（参照範囲。`=Sheet1!$A$1:$B$5`・定数・数式）、`scope`（シート名。省略・null でブック）、`comment`、`old`（`{ name, scope }`: 変える名前）、`delete` | 名前の定義（数式 > 名前の管理・名前の定義）。`old` なしで新しい名前（同じ範囲に同じ名前があるとき・使えない名前・読めない参照範囲はエラー）、`old` でその名前を `name`・`ref`・`comment` に変える（範囲は変わらない。名前を変えると、その名前を使う数式も新しい名前に書き換える）、`delete: true` で `name`（範囲 `scope`）を削除する。`xl/workbook.xml` の `definedNames` を書き換え、Excel が開くときに数式を計算し直すようにする |

* **オブジェクトの位置（`shape`・`picture`・`object`）:** `range`（`B2:D6`。範囲のセルにちょうど重なる）、または `at`（セル 1 つ）と `dx`・`dy`（セルの左上からのピクセル数）・`width`・`height`（ピクセル数）。ピクセルはグリッドが 100% で描く大きさで、列の幅・行の高さからアンカー（セルとセル内のオフセット。EMU）に直す。
* **編集の意味:** 編集そのものはExcel 互換レイヤー（§14.10.8、`crates/ras-workbook`）が行う。行・列・セルの挿入と削除では、全シートの数式と名前の定義の参照を付け替え、挿入した行・列には Excel と同じく前の行・列の書式を与える。編集したセルに依存する数式は、ほかのシートのものも含めて再計算し、その値をファイルに書く。結合セルや配列数式の一部だけを動かす編集、空でないセルをシートの外に押し出す挿入など、Excel が拒む編集はエラーにして、何も変えない。
* **書き込み:** ファイルは互換レイヤーのブックからは保存しない（spreadsheet-core で保存すると、持たないもの（フォームコントロールの VML など。spreadsheet-core の README）が落ち、持つものも書き方が変わるため）。読み込んだままのブックと編集後のブックのセル（数式・値・書式）を比べ、**変わったセルだけ**を元のファイルのシートの XML に書き戻す。それ以外（VBA プロジェクト、図形・画像、スタイル、共有文字列、変更のないシート）は、パートごと元のバイト列のまま残す。
  * 変わらなかったセルは、行・列の挿入と削除で位置が変わっても、番地以外は元の XML のまま書く（共有文字列・リッチテキスト・書式の番号）。書式だけが変わったセルは、書式の番号（`s`）だけを書き換える。新しく書く文字列はインライン文字列（`t="inlineStr"`）にする。リッチテキストは、インライン文字列の `r` ごとに `rPr`（`rFont`・`charset`（日本語などの ASCII 以外の名前は 128）・`b`・`i`・`strike`・`color`・`sz`・`u`・`vertAlign` をスキーマの順に）を書く。リッチテキストのセルのコピー・移動・並べ替え（書式も貼り付けるとき）では、文字ごとの書式も付いていく。
  * 書式は元のファイルの `xf` の番号を使う。ファイルに無い書式は `xl/styles.xml` に足す: 表示形式だけが違う書式（日付の入力など）は、元の `xf` に表示形式を付けたもの。それ以外（フォント・塗りつぶし・罫線・配置を変えた書式）は、spreadsheet-core にその書式のセルだけのブックを書かせ、できた `xf` とそれが指すフォント・塗りつぶし・罫線を元のスタイルの末尾に写す（同じ内容の要素が既にあれば、それを使う）。既存の `xf`・セルスタイル・差分書式（`dxf`）の番号は変わらない。
  * 列の幅・非表示・書式は `<cols>` の該当する列だけを、行の高さ・非表示・書式は `<row>` の属性だけを書き換える（アウトラインなど、ほかの属性は残す）。フィルターは `<autoFilter>` を書き直し（色・アイコンによる絞り込みなど、互換レイヤーが保持するだけの条件は元の要素を残す）、フィルターの範囲の名前（`_xlnm._FilterDatabase`）を足す・直す・消す。フィルターで隠れた行は `<row hidden="1">` になる。
  * 互換レイヤーが計算できない数式（VBA の関数を呼ぶ数式、外部ブックへの参照など。§14.10.8）は、ファイルの数式をそのまま保つ（値は保存されていたもの）。挿入・削除では、その参照も付け替える。上書き・クリアしたときだけ消える。
  * 共有数式（Excel がコピーした数式を保存する形）は、そのシートを書き換えるときに、セルごとの数式に展開する。動的配列数式は、新しく入力したものを配列数式（`t="array"`）として書く（既存のものは `cm` を保つ）。
  * 計算チェーン（`xl/calcChain.xml`）は削除し、`calcPr` に `fullCalcOnLoad="1"` を書く（Excel が開くときに再計算する。書かれた値は互換レイヤーの計算結果である）。
  * 図形・画像の編集（`shape`・`picture`・`object`）は、セルを書き換えない。シートの描画のパート（無ければ作る）と、そのリレーションシップ・コンテンツの種類・画像のパート、新しく描画を作ったときのシートの `<drawing>` だけを書き換える。
* **挿入・削除に付いていくもの:** そのシートの列の幅と書式（`cols`）・行の高さ・結合セル・条件付き書式・入力規則・フィルター（絞り込みの列も）・並べ替えの範囲・ハイパーリンク・保護する範囲、拡張（`extLst`）の条件付き書式・入力規則・スパークライン、名前の定義（印刷範囲などの組み込みの名前も）、テーブルの範囲（行の増減）、メモ・スレッド形式のコメント（セルと一緒に動き、セルが消えれば消える）、図形・画像・グラフ・コントロールのアンカー（行・列全体の挿入・削除のとき、オブジェクトの設定「セルに合わせて移動やサイズ変更をする」に従う）、フォームコントロール・ActiveX コントロールのリンクするセル、グラフの系列の参照、ピボットテーブルの位置と元データの範囲、ほかのシートの条件付き書式・入力規則の数式。
* **ファイルの書き換えでは行えないもの（エラーにして、Excel で行うよう案内する）:** テーブルの列をまたぐ列の挿入・削除、テーブルの見出しの行・テーブル全体の削除。一度に入力できるのは 200,000 セルまで。
* **ピボットテーブル:** 自動更新（`autoRefresh`）のピボットキャッシュは、編集でソースのセルの値が変わると、その編集と一緒に更新する（元に戻すときも一緒に戻る）。その上（左）での挿入・削除はピボットテーブルを動かす。ピボットテーブルの一部だけを動かす挿入・削除と、ピボットテーブルを含む範囲の削除は、Excel と同じくエラーにする（ピボットテーブルを動かすか `pivotDelete` で削除してから行う）。
* **安全性:** 書き換えたファイルは、書き込む前にExcel 互換レイヤーで読み戻し、セルの数式の有無と値が編集後のブックと一致することを確かめる（一致しなければエラーにして、ファイルを変えない）。書き込みは §14.9.3 と同じ（隣に書いてから置き換える。プロジェクトのブックは、前のファイルを `build/backup/` に残す）。Excel で開いているブック（所有者ファイル `~$Book.xlsm` がある、または書き込み用に開けない）は書き換えず、エラーにする。内容が変わらない編集（同じ値の入力）では、ファイルを書かない。
* **`-o <ファイル>`:** 書き換えたブックを別のファイルに書き、元のブックは変えない。**`--view`:** 書き換えた後のブックのグリッド（`ras book view --stdout` と同じ HTML）を標準出力に出す。
* **終了コード:** 成功すれば 0、できない編集・Excel で開いているブックは 1（理由を標準エラーに出す）、ブックを読めなければ 2。
* **エディタのシートプレビュー:** 「RAS: ブックをシートプレビューで表示」「RAS: シートプレビューを表示」が表示するブックのファイルは、シートプレビューで編集できる（`build/` の下の実行結果のブックと、デバッグ中の表示は読み取り専用）。ページは操作を上の編集として拡張に送り（`{ type: "edit", ops: [...] }`）、拡張は `ras book edit <ブック> --ops-file - --view --editable` を実行して、返った HTML でページを描き直す（選択・スクロール位置・表示中のシートは保つ）。できない編集は理由をシートプレビューの下に表示する。`ras book view` が作る HTML ファイル（ブラウザーで開くもの）は読み取り専用である。
  * 選択: クリック・Shift+クリック・ドラッグでセル範囲、行番号・列見出しで行・列全体、左上の角で全体。矢印キー・Tab・Enter・Home・Ctrl+Home・Ctrl+矢印（データの端）・PageUp / PageDown・Ctrl+A。結合セルは 1 つのセルとして扱う。Ctrl+クリック・Ctrl+ドラッグで範囲を足す（離れた複数の範囲。書式・クリア・Ctrl+Enter の入力・行と列の非表示は範囲ごとに行い、ステータスバーはすべての範囲を数える。行全体・列全体の挿入と削除は、離れた複数の行・列をまとめて行う。コピー・貼り付け・セルの挿入と削除・並べ替え・結合などは Excel と同じく「この操作は複数の選択範囲に対して実行できません。」とする）。
  * 移動・コピー: 選択範囲（セル）の枠をドラッグすると移動し（`move`）、Ctrl を押しながらならコピーする（`copy`）。データのあるセルの上に移動するときは「ここには既にデータがあります。置き換えますか?」と確かめる。
  * 文字ごとの書式: セルの入力・編集中（数式を除く）に一部の文字を選び、リボンのフォント名・フォント サイズ・拡大／縮小・太字・斜体・下線・フォントの色、Ctrl+B / Ctrl+I / Ctrl+U / Ctrl+5（取り消し線）、Ctrl+1（フォントだけのセルの書式設定: フォント名・スタイル・サイズ・下線・色・取り消し線・上付き・下付き）で、その文字だけに書式を設定する（`set` の `runs`）。文字を選ばずに設定すると、続けて入力する文字の書式になる。入力した文字は、Excel と同じくキャレットの前の文字の書式になる。書式を設定した文字列を F2・ダブルクリックで編集すると、文字ごとの書式を保って編集でき（数式バーで編集しても保つ）、上書きで入力すると書式の無い文字列になる。編集中はリボンのボタンがキャレットの文字の書式を示す。`=` で始めると文字ごとの書式は使わない（数式の入力）。
  * 入力: 文字を打つと上書きで入力を始め、F2・ダブルクリック・数式バーで今の内容を編集する。Enter で確定して下へ、Tab で右へ（Shift で逆）、Ctrl+Enter で選択範囲の全セルに入力、Alt+Enter でセル内の改行、Esc で取り消し。Ctrl+; で今日の日付、Ctrl+: で今の時刻を入力する（入力中はキャレットの位置に入れる）。
  * 関数の入力候補: 数式の入力中、打っている語で始まる関数（Excel 互換レイヤーが計算できるもの）と定義された名前を一覧に出し、↑↓ で選んで Tab で入れる（関数は `(` も付ける）。キャレットのある関数の引数（`VLOOKUP(lookup_value, table_array, ...)`。引数名は英語）を出し、今の引数を太字にする。
  * 数式の参照: `=`・`+`・`-` で始まる入力で、キャレットが演算子・`(`・`,`・`:`・空白の後にあるとき、セル・行番号・列見出しをクリックするとその参照を入れ（ドラッグ・Shift+クリックで範囲、結合したセルは結合した範囲）、入力（F2 でない入力）中は矢印キーでアクティブセルから参照を動かす（Shift で範囲、Ctrl でデータの端）。続けてクリック・矢印を使う間は同じ参照を置き換え、文字を打つと終わる。F4 でキャレットの参照の `$` を A1 → $A$1 → A$1 → $A1 の順に切り替える（行・列全体は $ の有無）。入力中の数式の参照は、色分けした枠でグリッドに示す（入れている参照は点線）。
  * 入力規則: リストのボタン（Alt+↓）で値の一覧を出し、選んだ値を入力する。エラーメッセージのスタイルが「停止」のリストのセルには、一覧に無い値（数式は除く）を入力できない（メッセージを出して入力を続ける。Excel の「再試行」）。「注意」「情報」のスタイルは確かめずに入力する。貼り付けは確かめない（Excel と同じ）。
  * 置換（Ctrl+H、検索の「置換」）: 一致する部分を「置換後の文字列」にして、セルの数式（値のセルは入力した内容）に入力し直す（`set`）。「置換」はアクティブセルが一致すれば置き換えて次を探し、「すべて置換」は一致するすべてのセルを 1 回の編集（1 回で元に戻せる）で置き換える。
  * Delete / Backspace で数式と値のクリア。Ctrl+C / Ctrl+X / Ctrl+V でコピー・切り取り・貼り付け（グリッドでコピーしたセルは `copy` / `move`、ほかのアプリケーションからのテキストはタブ区切りを `values` として貼り付ける。コピーしたセルは、表示されている値のタブ区切りテキストとしてクリップボードにも入る）。Ctrl+D / Ctrl+R で下・右へのコピー。グリッドでコピーしたセルは、右クリックの「値の貼り付け」「形式を選択して貼り付け…」（Ctrl+Alt+V。貼り付け・演算・空白セルを無視する・行列を入れ替える）で `pasteSpecial` として貼り付ける。
  * 挿入・削除: Ctrl++（Ctrl+Shift+;）と Ctrl+-、または右クリックのメニュー（切り取り・コピー・貼り付け・挿入・削除・数式と値のクリア）。行・列全体を選択していればその行・列を、セルを選択していれば Excel と同じダイアログ（右方向にシフト・下方向にシフト・行全体・列全体）で向きを選ぶ。離れた複数の行（または複数の列）を選択しているときは、後ろのものから順に挿入・削除する（1 回の編集で、元に戻すのも 1 回）。
  * リボン（数式バーの上。Excel のリボンと同じタブ・グループ・ボタンの配置。タブのダブルクリックで折りたたむ。編集できないページでは、編集するボタンを無効にし、折りたたんだ状態で始まる）:
    * ホーム: 元に戻す（元に戻す・やり直し）、クリップボード（貼り付け。▾ から値の貼り付け・書式の貼り付け・行列を入れ替える・形式を選択して貼り付け…。切り取り・コピー）、フォント（フォント名（▾ でシステムにインストールされているフォントの一覧。VS Code では拡張が OS から取得し（Windows は PowerShell の `InstalledFontCollection`、macOS は `NSFontManager`、Linux は `fc-list`）、プレイグラウンドではブラウザーの Local Font Access API で、最初に一覧を開いたときに許可を求める。取得できなければ Office の主なフォント。名前を入力してもよい）・フォント サイズ・フォント サイズの拡大と縮小・太字・斜体・下線・罫線（下・上・左・右・枠なし・格子・外枠・太い外枠。ボタンは最後に選んだ罫線）・塗りつぶしの色・フォントの色（ボタンは最後に選んだ色））、配置（上揃え・上下中央揃え・下揃え・左揃え・中央揃え・右揃え・折り返して全体を表示する・セルを結合して中央揃え。▾ から横方向に結合・セルの結合・セル結合の解除）、数値（表示形式（標準・数値・桁区切り・通貨・パーセント・日付・時刻・文字列）・通貨表示形式・パーセント スタイル・桁区切りスタイル・小数点以下の表示桁数を増やす／減らす）、セル（挿入・削除: セル…・シートの行・シートの列。書式: 行の高さ…・行の高さの自動調整・列の幅…・列の幅の自動調整・行／列を表示しない・行／列の再表示）、スタイル（条件付き書式: Excel と同じくサブメニューに分け、それぞれの「その他のルール…」はその種類のルールで新しい書式ルールを開く。セルの強調表示ルール（指定の値より大きい・小さい・範囲内・等しい・文字列・日付・重複する値）、上位/下位ルール（上位・下位 10 項目・10%、平均より上・下）、データ バー（塗りつぶし (グラデーション)・塗りつぶし (単色) の各 6 色）、カラー スケール（12 種類）、アイコン セット（Excel と同じまとまり（方向・図形・インジケーター・評価）と順番で 20 種類。アイコンはセルと同じく Excel の色と形で描く）、新しいルール…（Excel と同じ名前・順番のルールの種類（セルの値に基づいてすべてのセルを書式設定（書式スタイル: 2 色スケール・3 色スケール・データ バー・アイコン セット。最小値・中間点・最大値の種類（データ バーは自動も）・値・色、棒のみ表示・バーの外観（塗りつぶし (グラデーション)・(単色) と色、枠線なし・枠線 (実線) と色、負の値と軸…（負の値のバーの塗りつぶし・枠線の色、軸の設定と色のダイアログ）、棒の方向）、アイコン スタイル（Excel のダイアログと同じ順番のアイコンの一覧から選ぶ）・アイコンの順序を逆にする・アイコンのみ表示）・指定の値を含むセルだけを書式設定（セルの値・特定の文字列・日付・空白・空白なし・エラー・エラーなし）・上位または下位に入る値だけを書式設定・平均より上または下の値だけを書式設定（標準偏差 1〜3 上・下も）・一意の値または重複する値だけを書式設定・数式を使用して、書式設定するセルを決定）と、その設定・プレビュー・書式…（セルの書式設定: フォント（スタイル・下線・色・取り消し線）・罫線（なし・外枠と色）・塗りつぶし（背景色）・クリア）。Excel に無い「適用先」で、ルールを付けるセルを指定できる（既定は選択範囲。書式ルールの編集でも変えられる）。セルの強調表示ルールなどの簡単なダイアログの書式は Excel の既定の 6 種類か、ユーザー設定の書式…（セルの書式設定）。アイコンを 1 つずつ選ぶこと、書式の表示形式は、まだ指定できない）、ルールのクリア（選択したセルから・シート全体から）、ルールの管理…（Excel と同じダイアログ。書式ルールの表示（現在の選択範囲・このワークシート）、新規ルール・ルールの編集（ダブルクリックでも）・ルールの削除・▲▼で優先順位の変更、ルールごとの書式の見本・適用先・条件を満たす場合は停止。データ バー・カラー スケール・アイコン セットの編集では、しきい値の種類（最小値・最大値・数値・パーセント・数式・百分位）と値、アイコンの「>=」「>」も指定する。OK で `conditionalRules` の編集にまとめて書く。Excel 2010 以降の形式だけのルールのうち、アイコンを 1 つずつ選んだアイコン セットなどは、編集はできず、削除・移動・適用先の変更だけ）。`conditional` の編集。選択した範囲すべてに 1 つのルールを付ける）、編集（フィル: 下方向・右方向へコピー。クリア: すべて・書式・数式と値。並べ替えとフィルター: 昇順・降順・ユーザー設定の並べ替え…（複数の列で並べ替えるダイアログ。レベルの追加・削除、先頭行を見出しとして使うか）・フィルター（Ctrl+Shift+L）・クリア。検索と選択: 検索…・置換…・ジャンプ…）。ボタンはアクティブセルの書式を示す。取り消し線は Excel と同じくリボンに無く、Ctrl+5 で切り替える。
    * 挿入: テーブル（テーブル）、図（画像・図形）、コントロール（編集できるページのとき。フォーム コントロールの 9 種類を選んで、図形と同じくシートをドラッグして描く（クリックで既定の大きさ。横長に描いたスクロール バーは横向き）。ActiveX コントロールも 10 種類（`activeX`）を同じく描ける。Excel では開発タブの「挿入」にあるもの。VS Code で開く以上は開発用なので、開発タブは置かない）、テキスト（テキスト ボックス）、リンク（リンク）、メモ（新しいメモ・メモの編集・メモの削除）、記号と特殊文字。
    * 図形の書式（図形・画像・グラフ・コントロールを選択している間だけ出る）: 図形のスタイル（図形の塗りつぶし・図形の枠線。ボタンは最後に選んだ色、▾ から色・なし・`#RRGGBB`、枠線は太さ 0.25〜6 pt も）、配置（前面へ移動・最前面へ移動、背面へ移動・最背面へ移動、オブジェクトの選択と表示（Alt+F10 でも開閉。右のペインにシートのオブジェクトの一覧。前面のものが上で、グループは ▾ で開いて中のオブジェクトを並べる。クリックで選択（グループの中のオブジェクトはグループを選択し、ペインの操作はそのオブジェクトに行う）、目のボタンで表示・非表示（非表示のオブジェクトはシートに描かず、一覧に薄く出す）、すべて表示・すべて非表示、▲▼ とドラッグで同じ階層の中の重なり順（コントロールは除く）、ダブルクリック・F2 で名前の変更、↑↓←→・Enter で操作）、配置: 左揃え・左右中央揃え・右揃え、上揃え・上下中央揃え・下揃え（2 つ以上選択しているとき。選択したオブジェクト全体の端・中央に、回転して見えている外枠で揃える）、左右に整列・上下に整列（3 つ以上選択しているとき。両端のオブジェクトはそのままで、間隔を等しくする）、枠線に合わせる（オンの間、移動・サイズの変更で動かした辺をいちばん近いセルの枠線に合わせる。Alt を押しながらのドラッグでも合わせる）、回転: 右へ 90 度回転・左へ 90 度回転・上下反転・左右反転・その他の回転オプション（右のペインの回転））、サイズ（高さ・幅を cm で。▴▾・↑↓ で 0.1 cm ずつ。右下のボタンで右のペインの書式）、コード（プロジェクトのブックのとき: コードの表示。選択した図形・コントロールのイベントのコードを開く・登録する）。できない変更（線の塗りつぶし、グラフの書式・回転、コントロールの書式・回転・重なり順）のボタンは無効にする。選択を外すと隠れ、次に選択したときは同じタブに戻る。図形・コントロールは Ctrl / Shift+クリック（オブジェクトの選択と表示の一覧でも）で複数選択でき（選択済みのものはクリックで外す）、ドラッグ・矢印キーでの移動、Delete、塗りつぶし・枠線・回転・重なり順・サイズは選択したすべてに行う（できないものは飛ばす）。
    * 数式: ワークシート分析（数式の表示。Ctrl+` / Ctrl+Shift+@）、定義された名前（名前の管理（Ctrl+F3。名前・値・参照範囲・範囲・コメントの一覧、新規作成・編集・削除、選んだ名前の参照範囲の変更。OK で `name` の編集にして書く）・名前の定義（名前・範囲・コメント・参照範囲）。名前を変えると、その名前を使う数式も書き換える）。
    * データ: 並べ替えとフィルター（昇順・降順・並べ替え・フィルター・クリア）、クエリと接続（リンクの編集: ほかのブックへのリンクの一覧と状態（OK・不明・エラー: ソースが見つかりません）、値の更新・リンク元の変更（パスを入力する）・リンクの解除（確かめてから）。`externalLink` の編集にして書く）。
    * 表示: ズーム（ズーム・100%・選択範囲に合わせて拡大/縮小）、ウィンドウ（ウィンドウ枠の固定: 固定・先頭行の固定・先頭列の固定・解除。分割: 選んだセルの上と左で分割し、もう一度押すと解除する（`split`）。グリッドは分割して表示しない）。
  * 図形・画像: 挿入の「図形」で種類（線・四角形・基本図形・ブロック矢印・星・吹き出し）を選び、シートをドラッグして描く（`shape`。クリックだけなら既定の大きさ。Shift で縦横を同じに、線は水平・垂直・45° に。Esc で取り消し）。「テキスト ボックス」は描いた後に文字を尋ねる。「画像」はファイルを選び、アクティブセルの位置に挿入する（`picture`。ウィンドウより大きい画像は収まるように縮小する）。テキストの無いクリップボードの画像（スクリーンショットなど）を Ctrl+V で貼り付けても、アクティブセルの位置に挿入する。「曲線」はクリックした点を通る曲線、「フリーフォーム」はクリックで頂点を置く折れ線で、ダブルクリック（Enter）で終わり、始点のクリックで閉じた図形にする（Shift で 45° ずつ）。「フリーフォーム」でドラッグすると、Illustrator のペン ツールと同じく、その頂点からドラッグした方向へ伸びる方向線（反対側には同じ長さのもの）が出て、前の頂点からの区間が曲線になる（`shape` の `paths` に `C` の区間を書く）。描いている間の Ctrl+Z / Ctrl+Y（Ctrl+Shift+Z）は、最後の頂点を取り消す・やり直す。「フリーハンド」はドラッグした軌跡を描く。挿入した図形・画像は選択された状態になる。
  * 図形・画像・グラフの編集: 選択したオブジェクトは、ドラッグで移動し（Shift で水平・垂直だけ）、周りの 8 つのハンドルでサイズを変える（画像の角は縦横比を保つ。図形は Shift で保つ）。矢印キーで 1 ピクセル（Ctrl で 10 ピクセル）動かし、Delete / Backspace で削除し、F2・Enter・ダブルクリック（イベントの開けない図形）・右クリックの「テキストの編集…」で文字を変える（`object`。右のペインのテキスト）。上の丸いハンドルのドラッグで回転し（Shift で 15° ずつ）、Alt+→ / Alt+← で 15° ずつ回す。既定の図形（角丸四角形・矢印・吹き出し・円弧・スマイルなど、ECMA-376 の定義に調整ハンドルのあるもの）には黄色の調整ハンドルを出し、ドラッグで形を変える（`object` の `adjust`）。ドラッグ中は図形そのものを新しい形に変えて示す（ハンドルも動く）。ハンドルの位置と、マウスの位置にハンドルを最も近づける調整値は、定義のガイドの式をページで計算して求める（調整値はハンドルの最小値〜最大値に収める）。画像は、図形の書式の「トリミング」か右クリックの「トリミング」で、隠れた部分を薄く示し、黒いハンドルのドラッグで見える範囲を、画像のドラッグで見える部分を変える（`object` の `crop`。1 回のドラッグごとに書き込み、元に戻せる。Esc・Enter・ほかの場所のクリックで終わる）。▾ の「トリミングの解除」で画像全体に戻す。回転したオブジェクトは、選択の枠とハンドルも回り、辺のハンドルはオブジェクトの辺に沿ってサイズを変える（反対の辺は動かない）。右クリックに「図形の書式設定」「最前面へ移動」「前面へ移動」「背面へ移動」「最背面へ移動」「回転」。オブジェクトの書式はダイアログではなく、フォームのデザイナーのプロパティと同じく右のペインに出し（選択している間。× で閉じると、右クリックの「図形の書式設定」などで開くまで出さない）、変えた項目をその場で書き込む。ペインは Excel の図形の書式設定と同じくアイコンのタブに分け、最後にコードのタブを置く。タブの並びと項目の名前はセルの書式設定のペイン（表示形式・文字・塗りつぶしと罫線・プロパティ）と揃え、文字・塗りつぶしと線・効果・サイズとプロパティ・コードの順にする: 文字（コントロールの文字（Ctrl+Enter で確定）、フォント（フォント名・スタイル・サイズ・下線・色）、文字飾り（取り消し線）、文字の配置（横位置・縦位置）、文字の制御（図形内でテキストを折り返す・ActiveX コントロールの `WordWrap`）、余白（左・右・上・下。ボタンは自動も））、塗りつぶしと線（色・線の幅）、効果（影・反射・光彩）、サイズとプロパティ（サイズ（高さ・幅（cm）・回転（°）・左右反転・上下反転・ActiveX コントロールの `AutoSize`）、プロパティ（オブジェクトの位置関係・印刷）、保護（ロック・文字列のロック）、代替テキスト、コントロール（下記））、コード（オブジェクトの名前と、コードからの参照の書き方（`Sheet1.shapes("楕円 1")`、ActiveX コントロールは `Sheet1.CommandButton1`）、イベント（登録されている関数と、コードの表示・登録のボタン）、オブジェクト モデル（`Shape` のオブジェクト モデルの名前で、`Left`・`Fill.ForeColor.RGB`・`Placement`・`ControlFormat` などの今の値を、ブラウザーの開発ツールのように三角で開く一覧で示す。読み取りだけ））。Esc でセルの選択に戻る。フォームコントロールも、ドラッグ・ハンドル・矢印キーで移動とサイズの変更、Delete・右クリックの「削除」で削除できる（`object` の `shape`。書式・回転・重なり順は変えない）。右クリックの「コントロールの書式設定」（ActiveX コントロールは「プロパティ」）で開く右のペインで、種類に応じて文字（`Caption`・`Value`）・オン／オフ・入力範囲・リンクするセル・選択している項目・現在値・最小値・最大値・変化の増分・ページ単位の変化を変え、文字は F2・Enter・右クリックの「テキストの編集」・ダブルクリック（イベントの開けないとき）で、図形と同じくコントロールの上で変える（ボタン・ラベル・チェック ボックス・オプション ボタン・グループ ボックスの文字、ActiveX コントロールの `Caption`、テキスト ボックス・コンボ ボックスの `Value`。キャプションは Enter で改行、値は Enter で確定。Esc・Ctrl+Enter・ほかの場所のクリックで確定。リスト ボックスの値はペインで変える）。ActiveX コントロールも同じく動かし、サイズを変え、削除する。埋め込みオブジェクトは動かさない（選択はできる）。グリッドは、45°〜135°・225°〜315° に回転したオブジェクトのアンカーを、Excel と同じく回した箱として読む。フリーフォームの頂点の編集（右クリックの「頂点の編集」）では、頂点をドラッグで動かし、線の上の Ctrl+クリック（右クリックの「頂点の追加」）で頂点を足し、頂点の Ctrl+クリック・Delete で消す（`object` の `paths`）。Shift+クリックで複数の頂点を選び、まとめて動かす・消すほか、図形の書式の「配置」の揃え・整列（左揃え・左右中央揃え・右揃え・上揃え・上下中央揃え・下揃え・左右に整列・上下に整列）を選んだ頂点に使う。頂点の右クリックのメニューで、頂点の種類をアンカーポイント（方向線なし）・スムーズポイント（方向線が一直線で、片方を動かすともう片方も回る）・コーナーポイント（方向線を別々に動かす）に切り替える（今の種類にチェック）。頂点の編集の間の元に戻す・やり直し（Ctrl+Z / Ctrl+Y）は、頂点の編集を続けたまま、頂点の追加・削除・移動などを 1 つずつ戻す・やり直す。
  * 列の幅・行の高さ: 列見出しの右端・行番号の下端をドラッグする（選択中の列・行をまとめて変える）。端のダブルクリックで、描かれているセルの内容に合わせる。見出しの右クリックに「列の幅…」「行の高さ…」「非表示」「再表示」。
  * フィルター: 見出しのセルの右下のボタン（Excel と同じ ▼ の四角）で、Excel と同じ並びのメニュー（昇順・降順、「"見出し" からフィルターをクリア」、検索ボックス、表示する値のチェックリスト。日付は年・月・日のツリー、「(空白セル)」を含む）を出す。日付の多い列は「日付フィルター」、数値の多い列は「数値フィルター」（トップテン…を含む）、ほかは「テキスト フィルター」のサブメニューで、Excel の「オートフィルター オプション」（2 つまでの条件を AND / OR で。等しい・より大きい・以上・で始まる・を含むなど）と「トップテン オートフィルター」を出す。絞り込んでいる列のボタンはじょうごの絵になる。
  * フィルハンドル: 選択範囲の右下の ■ をドラッグすると `autofill`、ダブルクリックすると隣の列のデータの下端までコピーする。
  * シート見出し: 右クリックで「挿入…」「削除」「名前の変更」「コピーを作成」「シート見出しの色…」。見出しのダブルクリックで名前をその場で編集する（Enter・ほかの場所のクリックで確定、Esc で取り消し）。見出しの並びの右端の ＋ と「挿入…」は、シート名・コード名（空欄なら自動）・見出しの色を 1 つのダイアログで尋ね、表示しているシートの後ろに挿入する。プロジェクトのブックでは、エディタのコマンド（§14.16）で `objects/` のファイルと一緒に変え（シートの削除の確認もそちら）、ほかのブックとプレイグラウンドでは `sheet`・`tabColor` の編集で行う（プレイグラウンドでは、削除したシートの `objects/<コード名>.ras` も削除する）。
  * 元に戻す・やり直し（Ctrl+Z、Ctrl+Y / Ctrl+Shift+Z）: 拡張が編集の前のファイルの内容を保持し（ブックごとに 50 回分、合計 200 MB まで）、それを書き戻す。ほかのもの（Excel、`ras pack`、同期）がファイルを変えたら、履歴を捨てる。
* **制限:** 入力規則の編集、色・アイコン・平均より上などでの絞り込み、罫線の線種・色の指定、曜日・月名などのユーザー設定リストの連続データ、メモの追加・編集、図形の書式のうちパターン・内側の影などの効果、グループ化、グラフ・ActiveX コントロール・SmartArt の挿入、ActiveX コントロールの名前・色・フォントなどの変更、複数のオブジェクトの選択は、まだ行えない。並べ替えた範囲にある、互換レイヤーが計算できない数式は値になる。読み込めていないセルのあるブック（Excel 以外が作った一部のブック）は、そのセルを上書きする編集をエラーにする。Excel で開いているブックの編集（Excel を操作する経路）は無い。切り取って貼り付けたセルを参照するグラフの系列・条件付き書式の範囲は付け替えない（数式と名前の定義は付け替える）。互換レイヤーが計算できない数式のセルを切り取って貼り付けると、値になる。編集のたびにブックを読み直すため、大きなブック（10 万セル以上）では 1 回の編集に数秒かかる。

**新しいブック（`ras book new`）:** テスト・デバッグの入力にするブックを、CSV・JSON から新しく作る。シートの名前とコード名はプロジェクトのブック（`ras.toml` の `workbook`、`--template` で別のブック）に合わせ、`--sheet <シート>=<ファイル>`（シート名かコード名）の中身を A1 から書く。テンプレートに無いシートは後ろに足し、`--no-template` は `--sheet` のシートだけで作る。既にあるファイルは `--force` がなければ置き換えない。

```sh
ras book new test/fixtures/sales.xlsx --sheet Sheet1=data/sales.csv --sheet マスタ=data/master.json
```

* **CSV:** RFC 4180（`"` で囲んだ欄、`""`、欄の中の改行）。区切りは `,`（1 行目にタブがあって `,` が無ければタブ）。文字コードは UTF-8（BOM は有っても無くてもよい）、UTF-8 でなければ Shift_JIS。欄の値は、Excel でセルに入力したのと同じく読む（数値・日付・`TRUE` / `FALSE`・`=` で始まる数式、ほかは文字列）。
* **JSON:** 行の配列（`[["コード", "数量"], ["A1", 3]]`）か、オブジェクトの配列（キーを 1 行目の見出しにする。キーの順は最初に現れた順）。文字列は数値として読まず文字列のまま、`null` は空のセル。

**サンプルのブック（`ras book samples`）:** テストの入力にするブックを、元のブックを書き換えて作る。書き換えは `ras book edit` と同じ処理（Excel でセルを入力したのと同じ結果。数式は計算し直す）で、Excel は要らない。どのブックをどう書き換えるかをレシピ（JSON）に書いてリポジトリーに置き、作り直せるようにする。

```sh
ras book samples test/fixtures/samples.json            # レシピのブックをすべて作る
ras book samples test/fixtures/samples.json --only 誤り.xlsx
ras book samples test/fixtures/samples.json --check    # ファイルがレシピどおりか（違えば終了コード 1）
```

```json
{
  "source": "実際の報告書.xlsx",
  "samples": [
    { "output": "誤り.xlsx", "edits": [
      { "sheet": "台帳", "set": { "S14": "X", "AC52": "型式\n改行" } },
      { "sheet": "台帳", "clear": ["A80:AG80"] },
      { "op": "name", "name": "Print_Area", "scope": "台帳", "ref": "'台帳'!$A$1:$AG$70" },
      { "op": "sheet", "action": "remove", "sheet": "基本" }
    ] }
  ]
}
```

* パスはレシピのフォルダー基準。`edits` の要素は `ras book edit --op` の編集（`op` を持つもの）か、短い書き方の `{"sheet", "set": {セル: 入力}}`（入力は `--set` と同じ。`=` で始まれば数式）・`{"sheet", "clear": [範囲]}`。`sheet` を省いた編集は元のブックの最初のシート。
* 名前 `Print_Area` / `Print_Titles` をシートの範囲（`scope`）で定義すると、Excel と同じくそのシートの印刷範囲・印刷タイトル（`_xlnm.Print_Area`）になり、既にあれば置き換える。シートを削除すると、そのシートへの参照は Excel と同じく参照ごと `#REF!` になり（`基本!$E$17:$G$31` → `#REF!`）、数式を計算し直す。
* `--check` は作り直さずに、レシピで作ったものとファイルを比べる（§14.14 の `diff` と同じ比較）。テストの入力が手で変えられていないことを CI で確かめられる。

> **実装メモ（現行版）:** `ras book edit` の `activeX`（シートプレビューからの ActiveX コントロールの挿入）が書くパートとデータ（`xl/activeX`、`<controls>`、VML のシェイプ）は、Excel が保存したファイルの形に合わせ、本リポジトリの読み取り（グリッド、`object` の変更、コンパイラのコントロールの一覧）とテストで確認している。Excel 2021 では、10 種類を置いたブックとその大きさを変えたブックが開け、コントロールをクリックして有効にしても見た目（文字の大きさ）は変わらないことを確かめた。チェック ボックス・オプション ボタン・ラベルの色は、Excel がシートに置くものと同じウィンドウの色（`BackColor` `&H80000005`・`ForeColor` `&H80000008`）にする（ユーザーフォームのボタンの色ではない）。Excel が置くコントロールとの違いとして、フォントはブックの標準のフォント（例: 游ゴシック 11pt）ではなく上の既定のフォントであり、大きさを省略したときの大きさも Excel の COM（`OLEObjects.Add`）が置く大きさとは一部異なる（チェック ボックス・オプション ボタンは 144 × 30 px など）。

### 14.15 機械可読の診断・エラーの説明・互換レイヤーで使えない API の警告

* **`--message-format json`:** どのコマンドでも、エラー・警告を 1 行 1 件の JSON で標準出力に出す（人向けの表示は出さない）。

  ```json
  {"type":"diagnostic","code":"W0304","severity":"warning","message":"`Cells` は RAS では `cells` と書きます（…）",
   "file":"src/main.ras","range":{"start":{"line":3,"column":8},"end":{"line":3,"column":13}},
   "fixes":[{"file":"src/main.ras","range":{"start":{"line":3,"column":8},"end":{"line":3,"column":13}},"newText":"cells"}],
   "explain":"ras explain W0304"}
  ```

  `severity` は `error` / `warning` / `info` / `hint`。行・列は 1 始まりで、列は UTF-16 の符号単位（エディタと同じ数え方）。`fixes` は `ras check --fix` が行う編集で、あるときだけ付く。`related` は診断に関係する位置（二重に宣言した名前（`E0101`）の最初の宣言など）で、`file`・`range`・`message` を持ち、あるときだけ付く。人向けの表示では `= <説明>: <ファイル>:<行>:<列>` の行、言語サーバーでは `relatedInformation` になる。ユーザーフォームの検査（`forms/*.form.json`）の結果も同じ形で出す（`file` はフォームのファイル、`range` は問題のプロパティの位置で、始まりと終わりが同じ。位置が分からなければ `range` は無い）。
* **`ras explain <コード>`:** そのコードの意味、典型的な原因、直し方（一部は例）を表示する。コードを省略すると一覧を出す。コンパイラの出すすべてのコードに説明がある。人向けの表示では、エラーがあるときに `ras explain` を案内する。
* **`ras doc <名前>`:** 同梱の型定義とプロジェクトの宣言から、名前（`Range.find`・`Excel.Worksheet`・`msgBox`・`xlUp`・`path.join`。大文字小文字は区別しない）のシグネチャ、ドキュメントコメント、VBA での名前、Excel 互換レイヤーで使えるか（下の `W0510`〜`W0513` と同じ判定）を表示する。言語サーバーのクイック情報と同じ内容である。`--list` は型・列挙型・モジュールのメンバーの一覧（1 行に 1 つ。互換レイヤーで使えないものに印を付ける）、`--json` は JSON（`name`・`kind`・`signature`・`vba`・`doc`・`standIn`）。無い名前には、似た名前を示して失敗する。名前の先頭が型と関数の両方に当たるとき（`range`）、後にメンバーが続けば型（`Range.find` は `Excel.Range` の `find`）、続かなければ同じ大文字小文字で書いたものを選ぶ。
* **`ras doc --stand-in`:** 互換レイヤーが再現するオブジェクトのメンバーごとの対応状況の一覧を Markdown で出す（`--json` で 1 行 1 件の JSON。`object` が付く）。リファレンスの「Excel 互換レイヤーの対応状況」はこの出力であり、自動テストで一致を確かめる。
* **クイック情報:** 互換レイヤーが再現するオブジェクトのメンバーのクイック情報に、互換レイヤーで使えるか（使える・無い・Excel が必要・ブックに保存されない・計算できない）を表示する。`ras check --target stand-in` の設定によらず表示する。
* **`ras check --target stand-in`**（または `ras.toml` の `[lint]` `stand-in = true`）: Excel を使わない実行（`ras run`・`ras test`・Excel のないデバッグ実行）で使えないものを、実行する前に警告する。VBA として Excel で動かす分には問題のないコードなので、既定では出さない。

  | コード | 内容 | 実行時のエラー |
  |---|---|---|
  | `W0510` | Excel 互換レイヤーが再現するオブジェクト（`Application` / `Workbook` / `Worksheet` / `Range` / `Characters` / `Window` / `SortFields` / `ListRows` / `FileDialog` など。一覧は「Excel 互換レイヤーの対応状況」）にないメンバー、互換レイヤーに無いオブジェクトの型（`Excel.Chart` / `Excel.ChartObject` / `Excel.ChartObjects`）を書いたところ、互換レイヤーが計算できないワークシート関数（`WorksheetFunction`）、ランタイムにない VBA の標準関数 | 438（VBA の標準関数は 445） |
  | `W0511` | Excel そのものが必要な操作（`application.run`（文字列でプロジェクトの関数を指定したものを除く）と `types/*.d.ras` の手書き VBA、`getOpenFilename` / `getSaveAsFilename` / `fileDialog`） | 445 |
  | `W0512` | 作れない COM オブジェクト（`createObject("...")` に文字列リテラルで書いた ProgID、`new` するホストのクラス。`Scripting.FileSystemObject`・`Scripting.Dictionary`・`VBScript.RegExp`・`ADODB.Stream`・`Excel.Application` 以外）、得られないオブジェクト（`getObject` に文字列リテラルで書いたクラス。Excel のもの以外。パスが `""` なら作れるもの以外） | 429 |
  | `W0513` | 互換レイヤーがブックに保存しない書式の設定（`Font` / `Interior` / `Borders` / `Border` / `PageSetup` / `Tab` のうち、保存するもの以外。設定はできるが、実行中に設定した値を返すだけで、ブックの元の値は読めない） | なし |
  | `W0514` | 互換レイヤーで使えない引数の値（`sortFields.add` / `add2` の `customOrder`（ユーザー設定リスト）と、`dataOption` の `xlSortTextAsNumbers`）。数値・列挙型のメンバーで書いた引数だけを検査する | 1004 |

  互換レイヤーにあるメンバーの一覧（`crates/ras-compiler/stdlib/standin.json`）は、互換レイヤーの実装から `tools/standin/members.js` で作り、自動テストで実装と一致することを確かめる。`Font` / `Interior` / `Border` / `PageSetup` / `Tab` について、ブックに保存する設定の一覧も同じく作る。検査するのは、型の分かっているメンバーの参照だけである（`any` / `object` のメンバー（型定義で `object` を返すメンバー（互換レイヤーに無いオブジェクトを返す `Worksheet.queryTables` など、値によって種類の変わる `selection`・`FormatConditions.item` など、引数の有無で単体とコレクションが変わる `Worksheet.chartObjects(...)` など。§2.6.5）が返すオブジェクトのメンバーを含む）と、ユニオン型の値のメンバーは検査しない）。互換レイヤーに無いオブジェクト（`Excel.Chart` など）は、そのメンバーではなく、型を書いたところ（変数・引数の型、`as`）で 1 回警告する（そのオブジェクトを返すメンバー（`ws.chartObjects()` など）は、そのメンバーが警告される）。引数の値は、上の `W0514` のものだけを検査する（ほかのシートのテーブルを参照する数式のあるシートの別のブックへのコピーなど、ブックの中身によるものは実行するまで分からないため検査しない）。

### 14.16 シートの追加・複製・削除・名前の変更（`ras sheet`）

シートの追加・複製・削除・名前の変更を、Excel を操作せずに VS Code と CLI から行えるようにする。シートとそのファイル（`objects/<コード名>.ras`。§12.2）は一対一なので、コマンドは**ブックのシートと `objects/` のファイルを一緒に**変える。

```sh
ras sheet list                                   # シートの一覧（見出しの名前・コード名・ファイル・表示状態）
ras sheet add 集計                               # シート「集計」を末尾に追加し、objects/Sheet3.ras を作る
ras sheet add 集計 --code-name Summary --after Sheet1
ras sheet copy Sheet1 4月                        # Sheet1 を複製して「4月」にし、objects/Sheet1.ras も複製する
ras sheet remove Sheet3                          # シートとファイルを削除する
ras sheet rename Sheet1 --name 売上 --code-name Sales
```

* **シートの指定:** コード名か見出しの名前で指定する（両方に当たるときはコード名のシート。§14.14 の `--sheet` と同じ）。対象はワークシートだけで、グラフシートと `ThisWorkbook` は扱わない。
* **書き込み先:** 同期・`ras pack` と同じく、ブックが Excel で開かれていれば Excel を操作し（Windows のみ）、閉じていればブックのファイルを直接書き換える（§14.9。原子的な書き込み・バックアップ・書き込み後の検証は §14.9.3 と同じ）。
  * Excel で開いているブックに行った変更は、Excel で保存するまでファイルには入らない（コマンドは保存しない）。その間のコード名の検査は、開いているブックで行う（§12.2）。
  * マクロの実行中・中断モード中・セルの編集中は行わない（§14.6）。エラーにして、何も変えない。
* **一括性:** ブックを変えてから `objects/` のファイルを変える。途中で失敗した場合は、ブックを元に戻す（Excel で開いているブックでは、足したシートを削除する・名前を戻す。削除は最後に行い、失敗したら何も変えない）。
* **操作:**

  | コマンド | ブック | `objects/` とソース |
  |---|---|---|
  | `add <見出しの名前>` | 空のワークシートを追加する。位置は `--before <シート>` / `--after <シート>`（既定は末尾）。コード名は `--code-name`（既定は Excel と同じく、空いている最初の `Sheet<番号>`） | `<コード名>.ras` を作成する（§14.7.2 と同じコメントだけのファイル） |
  | `copy <シート> [<見出しの名前>]` | シートを複製する。位置は `--before` / `--after`（既定はコピー元のすぐ後ろ）。見出しの名前の既定は Excel と同じ `<元の名前> (2)`、コード名は `--code-name`（既定は `add` と同じ） | コピー元のファイルを、内容を変えずに `<新しいコード名>.ras` として写す（§14.7.2 の複製と同じ） |
  | `remove <シート>` | シートを削除する | `<コード名>.ras` を削除する |
  | `rename <シート>` | `--name` で見出しの名前を、`--code-name` でコード名を変える（どちらか、または両方） | コード名を変えたときは、ファイル名を変え、プロジェクト全体（`src/`・`objects/`・`forms/`・`test/`）のそのコード名への参照を書き換える（エディタの名前の変更と同じ。§16.2.5） |

* **名前の検査:** 見出しの名前は Excel の規則に従う（31 文字まで、`: \ / ? * [ ]` を含まない、前後が `'` でない、ほかのシートと大文字小文字を区別せずに重ならない）。コード名は VBA の識別子で、ほかのシート・モジュール・フォームの名前（§12.1.1）と重ならないもの。違反はエラーにして、何も変えない。
* **`remove` の確認:** 次の場合は、理由を表示して削除しない。`--force` を付けると削除する。
  * ファイルにコードがある（コメントだけのファイルは対象外）。
  * プロジェクトのソースに、そのコード名への参照がある（削除するとコンパイル エラーになる。参照の位置を表示する）。
  * ブックの数式・名前の定義に、そのシートへの参照がある（削除すると `#REF!` になる。参照しているセルと名前を表示する）。
  * 表示されているシートがほかに無い場合は、Excel が削除を拒むので、`--force` を付けてもエラーにする。
* **`rename --name`:** ブックの数式・名前の定義・グラフなどのそのシートへの参照は、Excel で開いていれば Excel が付け替える。ファイルを直接書き換えるときは、ras が数式と名前の定義を付け替える。ソースの中でシートを見出しの名前の文字列で指している箇所（`worksheets("売上")`）は書き換えず、位置を警告として表示する（コード名で参照していれば影響が無い。§13.4）。
* **ファイルを直接書き換えるときの制限:**
  * `add`: シートのパート・`xl/workbook.xml`・リレーション・`[Content_Types].xml` と、VBA プロジェクトのあるブックではドキュメントモジュール（`VBA/dir`・`PROJECT`・`PROJECTwm`。§14.9.2）を追加する。
  * `copy`: セルの値・数式・書式・結合セル・列の幅と行の高さ・条件付き書式・入力規則・シートの表示設定を複製する。テーブル・ピボットテーブル・グラフ・図形・画像・コントロール・コメントのあるシートは、ファイルの書き換えでは複製できない（エラーにして、Excel でブックを開いて行うよう案内する）。
  * `remove`: シートのパートと、そのシートだけが使うパート（図形・コメントなど）を削除する。そのシートを指していた数式・名前の定義は、Excel と同じく `#REF!` にする。計算チェーン（`calcChain.xml`）は削除し、Excel に作り直させる。
  * `rename --name`: 数式（セル・条件付き書式・入力規則）、名前の定義、グラフの参照、ハイパーリンクの移動先、ピボットテーブルの元のシートを付け替える。
  * コード名が記録されていないシート（Excel 以外で作ったブックなど。コード名は並び順から `Sheet<番号>` と決まる）があるブックでは、シートの増減でコード名がずれないように、先に全シートのコード名をファイルに書き込む。
  * バイナリ形式のブック（`.xlsb`）は、ファイルの書き換えでは扱えない（エラーにして、Excel でブックを開いて行うよう案内する）。
* **VS Code:** 拡張は同じ操作をコマンドとして出す（LSP の `workspace/executeCommand` に委譲。§7.4）。
  * 「RAS: シートを追加」「RAS: シートを複製」「RAS: シートを削除」「RAS: シートの名前を変更」。エクスプローラーの `objects/` とその中のファイルの右クリック、シートのファイルのエディターのタイトルバー、シートプレビュー（§14.14）の見出しの右クリックから実行できる。
  * 見出しの名前・コード名・位置は入力欄で尋ねる。削除は、`remove` が拒む理由（コードがある、参照がある）を示した確認のダイアログを出し、承諾されたら `--force` と同じ動作をする。
  * エクスプローラーで `objects/` のファイルの名前を変えたときは、シートのコード名も変えるかを尋ね、承諾されたら `rename --code-name` と同じ動作をする。ファイルを削除したときは、シートも削除するかを尋ねる（しなければ、次の同期でファイルを作り直す。§14.7.2）。
  * 追加・複製の後は、作成したファイルを開く。ブックのファイルを書き換えた場合は、開いているシートプレビューを更新する。
  * 拡張は言語サーバーのコマンド `ras.sheet` を呼ぶ。引数は `{ action: "add" | "copy" | "remove" | "rename" | "list", sheet, name, codeName, before, after, force }`、結果は `--json` と同じ形（拒んだときは `{ ok: false, refused: [理由] }`、できなかったときは `{ ok: false, message }`）。
* **Excel で行った操作:** Excel でシートを追加・複製したときは、次の同期がファイルを作成する（§14.7.2）。Excel でシートを削除した・コード名を変えたときは、対応するシートの無いファイルが `E0610` になり、メッセージでファイルの削除・名前の変更を案内する（VS Code ではクイックフィックスで行える）。
* **`--json`:** 結果（行った操作、作成・削除・名前を変えたファイル、書き換えた参照の数、警告）を 1 つのオブジェクトで出力する。
* **終了コード:** 成功すれば 0、`remove` が理由を示して削除を拒んだ場合（`--force` で削除できる）は 1、それ以外で行えなかった場合（名前の検査の違反、シートが無い、Excel が操作を受け付けない、書き込みの失敗、コンパイル エラーなど）は 2。`--json` でも同じ。

### 14.17 Excel での実行・コンパイル・比較（`ras excel`）

プロジェクトをブックのコピーに書き込み、そのためだけに起動した Excel で関数を実行する、または VBA をコンパイルする（Windows のみ）。互換レイヤー（§14.10.8）では確かめられない実際の Excel での動作や、手書き VBA を含むブックのコンパイルを、CLI だけで確かめるために使う。VBE のダイアログで止まったまま人手で閉じる必要はない。

```sh
ras excel compile                                   # VBA をコンパイルしてエラーの位置を示す
ras excel run Report.rebuildReport                  # 関数を実行する（モジュール名は省ける）
ras excel run checkReport "C:\data\報告書.xlsx" 3 --json
ras excel run Hand.boom --book Hand.xlsm --timeout 60
ras excel run ask --msgbox vbNo --inputbox 山田       # MsgBox・InputBox に応答する
ras excel run exportSheet --dialog "形式=TSV|OK"      # dialog モジュールのダイアログに応答する
ras excel run importData --open-file "C:\data\入力.xlsx" --save-file "C:\out\結果.csv"   # ファイルのダイアログに応答する
```

* **ブック:** `--book`、なければ `ras.toml` の `project.workbook`。ブックそのものは書き換えない。`build/excel/run-<時刻>/` にコピーし、オフライン書き込み（`ras pack` と同じ。§14.9）でプロジェクトを書き込んだもの（`.xlsx` は `.xlsm` に変換する）を開く。書き込めない場合（コンパイル エラー、ドリフト・同名の手書きモジュール。`--overwrite` で上書きする）は何もしない。実行の前の状態を `before/` に、実行の後に開いているブックを `after/` に保存する。フォルダーは新しい 5 回分を残す。
* **Excel:** 新しいインスタンスを起動する（ユーザーが開いている Excel は使わない）。既定では、通常の大きさのまま画面の外に置いて表示する（`--visible` で画面の中に表示）。非表示にしないのは、非表示の Excel では `Worksheet.Activate` でブックが切り替わらないなど動作が異なるため。最小化しないのは、最小化した Excel では `Validation.Add` がエラー 1004 になるため（Excel 2021）。画面の外の窓はフォーカスを取らず、Excel は終了時にその位置を覚えない。
  * 起動する間だけ、VBE のエラー トラップ（レジストリの `HKCU\Software\Microsoft\VBA\7.1\Common` の `BreakOnServerErrors`）を「エラー処理対象外のエラーで中断」にし、VBE が読んだらすぐ元の値に戻す（VBE はこの値を起動時に一度読み、書き戻さないので、その Excel だけが変わる）。既定の「クラス モジュールで中断」では、クラス モジュール（プロジェクトのクラス、`Dialog`、テストのアロー関数）から処理されずに出るエラーは、呼び出し元にハンドラがあってもそこで中断し、`Application.Run` がエラー 40040 になるため。JavaScript で実行するときと同じく、エラーは呼び出し元の `try` / `catch` とマクロ入口のハンドラに届く。`AutomationSecurity` を低にしてブックのマクロ（`Workbook_Open` を含む）を動かす。終わったらブックを保存せずに閉じて終了させ、終了しなければプロセスを終わらせる（`--keep-open` は `--visible` のときに Excel を残す）。
* **ダイアログ:** 呼び出しの間は §14.10.6 のダイアログ監視を「位置の取得」の応答で動かす。表示されたダイアログの内容を読み取り、次のように応答して、結果に含める。
  * `MsgBox` など: 既定の応答（§14.10.6 の `dismiss` と同じ）。`--msgbox <vbYes など>` を与えると、`MsgBox`（標準のメッセージ ボックス）に表示された順にその結果のボタンを押す（ボタンの ID が `vbOK` 1〜`vbNo` 7 と同じ）。既定の応答では閉じられない「はい・いいえ」のダイアログも、これで先へ進める。
  * `InputBox`（VBA の `InputBox` と Excel の `Application.InputBox`）: `--inputbox <文字列>` を与えると、表示された順に入力欄にその文字列を入れて OK を押す（`Application.InputBox` はボタンが窓でないので Enter）。与えなければ既定の応答（キャンセル）。
  * ファイルのダイアログ（`GetOpenFilename`・`GetSaveAsFilename`・`Application.FileDialog`）: `--open-file <パス>`（開くダイアログ）・`--save-file <パス>`（保存のダイアログ）を与えると、表示された順にファイル名の欄にそのパスを入れて「開く」「保存」を押す。`false` はキャンセル。与えなければ既定の応答（キャンセル）。
  * ダイアログは、現れてから中身（子ウィンドウの数）が 0.3 秒変わらなくなるのを待ってから読んで応答する（最長 3 秒）。Windows はファイルのダイアログを少しずつ作るため（開くダイアログの直後の保存のダイアログは、ファイル名の欄がボタンより後にできる）。
  * `dialog` モジュールの `choose` / `Dialog.show()`: `--dialog <応答>` を与えると、関数を呼ぶ前に `Application.Run` で `RAS_Dialogs.answerDialog` に渡し、ダイアログは表示せずに応答する（§14.11.15）。実行の後に、応答したダイアログと使わなかった応答を表示する。使わなかった `--msgbox` / `--inputbox` / `--open-file` / `--save-file` も表示する。
  * VBA の実行時エラー: 「デバッグ」を押し、VBE の選択位置（`ActiveCodePane.GetSelection`）からモジュール・行・その行のコードを読み取ってから、VBA プロジェクトをリセットする（VBE の「リセット」）。`Application.Run` は「デバッグ」を押した時点でエラー（40040）を返して中断モードが残るため、読み取りとリセットは呼び出し側でも行う。
  * コンパイル エラー（VBE のメッセージ）: 「OK」で閉じ、同じく位置を読み取ってリセットする。
  * RAS のエラー（マクロ入口・イベントのハンドラに届いたもの。§12.4）: 関数を呼ぶ前に `RAS_ErrorDialogs False`（§12.4.1）でダイアログを出さないようにし、呼んだ後に `RAS_LastError` でエラー番号・説明・マクロ名（イベント名）・`.ras` の位置を受け取る。ダイアログを待たずに済む。RAS のランタイムの無いブック（`compare` の元のブック）では、従来どおり RAS のエラー表示（タイトル「RAS」の `MsgBox`）を「OK」で閉じてメッセージから読み取る。
  * 位置の読み取りには Excel の「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」が必要。無い場合は、位置が読めない旨を示して続ける。
* **位置:** VBA のモジュールと行は `build/<モジュール>.rasmap`（§14.8）で `.ras` のファイルと行に変換する（その行に対応が無ければ、上の最も近い行）。手書き VBA のモジュールは VBA の位置だけを示す。
* **`run`:** `Application.Run "'<ブック名>'!<モジュール>.<関数>"` で呼ぶ。VBA の予約語と同じ名前の関数（`write` → `write_` など）は、生成したモジュールから VBA の名前を探して呼ぶ。引数は、整数と `true` / `false` はその型で、それ以外は文字列で渡す。戻り値は文字列にして表示する（`Empty` は表示しない）。`--timeout <秒>`（既定 600、0 で無制限）を過ぎても終わらなければ Excel を終わらせる。実行の後、開いているブックそれぞれのコピーを保存し、開いたときのファイルとの差分（§14.14 の `diff` と同じ形式）を表示する。保存されていない新しいブックは名前だけを示す。
* **`compile`:** VBE の「VBAProject のコンパイル」（コントロール 578。§14.6）を実行する。コンパイル エラーは VBE が `Execute` の後に表示するため、ダイアログが出て閉じるまで（出なければ 2 秒）待つ。
* **`compare`:** 移植の確認のため、元のマクロのブック（`--baseline`）と、プロジェクトを書き込んだブックのコピーで、同じ関数を同じ引数で実行して結果を比べる。
  ```sh
  ras excel compare checkReport "C:\data\報告書.xlsx" --baseline 元.xlsm
  ras excel compare Main.run --baseline 元.xlsm --baseline-entry Module1.Run --ignore "エラー!G1" --ignore 履歴
  ```
  * それぞれを、そのためだけに起動した Excel で、`run` と同じく実行する（ダイアログの扱いも同じ）。元のブックで実行するマクロは `--baseline-entry`（省略時は関数と同じ名前）。
  * 応答は `run` と同じく指定する。`--msgbox` / `--inputbox` / `--open-file` / `--save-file` は両方の実行で、それぞれ最初から表示された順に使う。`--dialog` は移植の側だけ（`dialog` モジュールがある）。
  * 両方とも、ブックを `build/excel/run-<時刻>/book/` に、ファイルである引数をそのコピー `files/` に置いて実行する（どちらの実行も元のファイルから改めてコピーする）。マクロが書き出す `ThisWorkbook.Path` や入力ファイルのパスが、両方で同じになる。
  * 比べるもの: 実行の結果（戻り値・エラー番号・時間切れ。元のブックの実行時エラーはダイアログの番号、移植の RAS のエラーは `RAS_LastError` の番号で比べる）、表示されたダイアログ（種類・文・応答の順。エラーのダイアログはエラー番号で比べるので含めない。VBA の止まった位置は比べない）、実行の後に開いているブック（実行したブックどうし、ほかは名前で対応付ける。§14.14 の `diff` と同じ形式で「元 → 移植」の差分を表示する）。`--ignore <シート名>` / `--ignore <シート名>!<範囲>` に当たるセルは比べない（日時など毎回変わるもの）。
  * `--json` は `entry`・`args`・`baseline` / `port`（`workbook`・`macro`・`seconds`・`timedOut`・`returned`・`error`・`failed`・`openError`・`dialogs`）・`workbooks`（`name`・`role`: `main` / `other`・`same`・`diff`・`note`）・`same` を出力する。
  * 終了コードは、同じなら 0、違いがあれば 1、どちらかのブックを開けない・プロジェクトを書き込めないなどで比べられなければ 2。
* **`--json`:** `workbook`（開いたコピー）・`ok`・`dialogs`（`kind`: `message` / `input` / `file` / `runtimeError` / `compileError` / `rasError` / `other`、`title`・`texts`・`answer`・`reset`・`error`（`number`・`description`）・`location`（`module`・`line`・`code`・`ras`（`file`・`line`）））・`entry`・`args`・`seconds`・`returned`・`error`（`number`・`description`。`RAS_LastError` で受け取ったものは `procedure`・`ras`（`file`・`line`）も）・`timedOut`・`workbooks`（`name`・`path`・`changed`・`saved`・`diff`）・`compiled`・`answeredDialogs`（`--dialog` で応答したダイアログ）・`unusedAnswers`（使わなかった応答）を 1 つのオブジェクトで出力する。
* **終了コード:** 正常に終われば 0、実行時エラー・コンパイル エラーで止まった、または時間切れで終わらせた場合は 1、書き込めない・Excel を起動できないなどで実行できなければ 2。

## 15. プロジェクト構成

### 15.1 ディレクトリ

```
myproject/
  ras.toml
  src/            *.ras（標準モジュール。ファイルごとに 1 つ。§12.1.1）
  objects/        シート・ThisWorkbook のモジュール（<コード名>.ras、ThisWorkbook.ras）。VBE の「Microsoft Excel Objects」に当たる（§12.2）
  vba/            非管理の VBA モジュール・ユーザーフォーム（双方向同期）
  forms/          ユーザーフォームのデザイン（*.form.json）とコードビハインド（*.ras）（§14.11）
  types/          追加の型定義（*.d.ras）
  ribbon.xml      ブックのリボン（Custom UI の XML。§12.5）
  test/           テスト（*.test.ras）とテスト用のヘルパー・フィクスチャ。ビルドには含めない（§14.12）
  build/          生成物（.bas / .cls / .rasmap）
  build/sync/     同期・ras pack が前回書き込んだコード（VBE で足したコードの取り込みに使う。§14.7.3）
  build/debug/    デバッグ実行用の JavaScript とソースマップ（§14.10）
  build/test/     テスト実行用の JavaScript と、失敗したテストのブック（§14.12）
```

### 15.2 `ras.toml`

```toml
[project]
name = "SalesReport"
workbook = "C:/work/SalesReport.xlsm"

[target]
host = "excel"          # 現状 "excel" のみ
vba6 = true             # VBA6(32bit Office 2007以前)用の Declare も出力
codepage = 932

[build]
opt-level = 1           # 0: 展開なし / 1: ループ内自動展開 / 2: 積極的
inline-threshold = 40
erl = true              # 行番号付与

[pack]
backup-generations = 5
# sign = "cert:CurrentUser/My/<thumbprint>"   # 再署名に使う証明書
web = false             # true: RAS on web 用にソースを埋め込む（--web と同じ。§14.9.7）

[doevents]
enabled = true
interval-ms = 100       # DoEvents を呼ぶ最短間隔
loop-threshold = 10000  # 回数が定数のループで挿入対象とする最小回数

[sync]
enabled = true
compileCheck = true
shared-memory-mb = 64
pull-unmanaged = true   # 同期・ras pack のときに、ブックの手書きの VBA を RAS に変換して取り込む（§14.7.1）。false なら vba/ の標準・クラスモジュールを ras pack でブックに書き戻す（§14.7.5）
sheet-files = true      # 同期のときに、ファイルの無いシート・ThisWorkbook に objects/<コード名>.ras・objects/ThisWorkbook.ras を作成する（§14.7.2）

[test]                  # §14.12.9
include = ["test/**/*.test.ras"]
timeout-ms = 10000

[[shared]]              # §15.2.1
path = "../common"
```

#### 15.2.1 共有するモジュール（`[[shared]]`）

いくつかのプロジェクトで同じモジュールを使うときは、そのモジュールを 1 つのフォルダーに置き、各プロジェクトの `ras.toml` の `[[shared]]` で取り込む。プロジェクトの間でファイルを写し合わずに済み、直すところが 1 か所になる。

```toml
[[shared]]
path = "../common"          # 共有するモジュールのフォルダー（ras.toml のフォルダーからの相対パス、または絶対パス）

[[shared]]
path = "../form2e"
into = "src/form2e"         # プロジェクトの中での場所。省略時は "src"
```

* **`src/` のファイルとして扱う:** フォルダーの中の `.ras` ファイル（サブフォルダーのものを含む）は、`into` の場所に置いた `src/` のファイルと同じに扱う。上の例の `../form2e/layout.ras` は `src/form2e/layout.ras` として `import { header } from "src/form2e/layout"` で取り込み、モジュール名 `Layout` でも呼べる（§12.1.2）。`ras build`・`ras pack`・同期・`ras run`・`ras test`（`--excel` を含む）・デバッグ実行・エディタで、プロジェクトのファイルと区別しない。`.d.ras` は型定義（§15.3）になる。
* **共有するファイルの `import`:** 共有するファイルの中の `import` も、取り込んだプロジェクトの中でのパスで書く（`../common/lib/num.ras` から `../common/str.ras` は `"src/str"`）。そのため、同じフォルダーはどのプロジェクトでも同じ `into` で取り込む。
* **`into`:** `"src"` か、`src/` の中のフォルダー（`"src/form2e"`）。それ以外はエラーにする。シート・`ThisWorkbook`・フォームのファイル（`objects/`・`forms/`）とテストは共有できない。テストは各プロジェクトの `test/` に置く（`[test] include` は `into` の場所で照合する）。
* **名前の重なり:** 共有するファイルのモジュール名が、プロジェクトのファイル・ほかの共有するファイル・シート・フォームと大文字小文字を区別せずに重なるときは、プロジェクトの中のファイル同士と同じくエラーにする（§12.1.1）。
* **位置の表示:** 診断・実行時エラー（`RAS_LastError` を含む）・テストの結果・ソースマップは、共有するファイルを実際の場所で示す（プロジェクトのフォルダーからの相対パス。`../form2e/layout.ras:2:12`）。別のドライブにあるときは絶対パス。
* **VBE で直したコード:** VBE で共有するファイルのモジュールに足したコードの取り込み（§14.7.3）は、共有するフォルダーのファイルに書き込む。そのファイルを取り込むほかのプロジェクトにも入る。
* **監視:** `ras build --watch`・`ras test --watch` は、共有するフォルダーも監視する。エディタの外で変えた共有するファイルは、言語サーバーが次にプロジェクトを検査するとき（ファイルの編集・保存）に読み直す。
* フォルダーが無いときは、`ras.toml` の誤りとしてエラーにする。

### 15.3 ホスト型定義

* Excel オブジェクトモデル（`Excel.Range`, `Excel.Worksheet` 等）と Office・VBA 標準関数の型定義を同梱する。
* その他の COM ライブラリ（ADODB 等）は `ras typegen` でタイプライブラリから生成する。生成した型を使ったコードは既定で遅延バインディング（`Object` + `CreateObject`）で出力し、参照設定への依存を避ける（`@earlyBinding` で事前バインディングに切り替え。未実装）。
  * **`ras typegen <ファイル> [-o <出力>] [--stdout]`:** タイプライブラリのファイル（MSFT 形式の `.tlb`、またはそれを `TYPELIB` のリソースに持つ PE ファイル `.dll` / `.olb` / `.ocx` / `.exe`）を読む。レジストリも COM も使わないので、どの OS でも動く。既定の出力は、プロジェクトの `types/<ライブラリ名>.d.ras`。古い SLTG 形式はエラー。
  * **出力:** ライブラリ名の `declare namespace` に、列挙型（定数の値）、インターフェイスとディスパッチ インターフェイス（`restricted` の型・メンバーと `_NewEnum` は除く）、coclass を書く。名前はタイプライブラリの綴りのまま（§15.3.1 の camelCase の変換は同梱の型定義だけのもの）。helpstring は JSDoc、既定値は `@param 名前 default 値` になる。同梱の型定義とプロジェクトのほかの `types/*.d.ras` に既にあるものは書かず、`// (declared already)` のコメントにする: 同じ名前空間の同じ名前の型（`ADODB` の `Stream`、`Excel` の `Range`。同梱の型定義のあるライブラリでは、同梱に無い型だけを足す）と、同じ名前の列挙型の定数（定数はグローバルな名前。同じライブラリの前の列挙型の定数も。Word の `emptyenum`、PowerPoint と Word のグラフの `xl…` の定数）。
  * **メンバー:** 引数の無い `propget`（と `propput` / `propputref`）とディスパッチ インターフェイスの変数はプロパティ（`propput` の無いものは `readonly`）、引数のある `propget` は `@property` の付いたメソッド（DISPID 0 なら既定メンバーとして呼び出しのシグネチャも）、それ以外はメソッドにする。`HRESULT` を返すメソッドは `[retval]` の引数を戻り値にし（無ければ `void`）、`lcid` の引数は除く。`[out]` のポインターの引数は `byref`、`[optional]`・`[defaultvalue]` と `cParamsOpt` の引数は省略可能、`vararg` の最後の引数は `...rest`。
  * **型:** `VT_I2` → `short`、`VT_I4`・`VT_INT`・`VT_UI2`・`VT_UI4`・`VT_UINT`・`VT_ERROR` → `int`、`VT_UI1` → `byte`、`VT_R4` → `float`、`VT_R8` → `double`、`VT_CY` → `currency`、`VT_DATE` → `date`、`VT_BSTR` → `string`、`VT_BOOL` → `boolean`、`VT_VARIANT` → `any`、`VT_DISPATCH`・`VT_UNKNOWN` → `object`、`VT_DECIMAL` → `decimal`、`SAFEARRAY(T)` → `T[]`。ライブラリの列挙型・インターフェイス・coclass はその名前、別名（`typedef`）はその型。構造体・共用体・ほかのライブラリの型（`IDispatch` / `IUnknown` は `object`）・64 ビット整数は `any`。
  * **coclass:** 既定のインターフェイスを `extends` したインターフェイスにし、JSDoc に CLSID・イベントのインターフェイス・`@progId <ライブラリ名>.<クラス名>` を書く。
* **`@progId`:** 型定義（`.d.ras`）のインターフェイスの JSDoc に `@progId Lib.Class` があると、`new Lib.Class()` は `CreateObject("Lib.Class")` になり、`createObject("Lib.Class")`（文字列リテラル）はその型を返す（同梱の `Scripting.FileSystemObject` などと同じ）。
* **Scripting Runtime と VBScript の正規表現:** `Scripting`（`FileSystemObject`・`File`・`Folder`・`Files`・`Folders`・`TextStream`・`Dictionary`）と `VBScript`（`RegExp`・`MatchCollection`・`Match`・`SubMatches`）の型定義も同梱する。どちらも参照設定に入っていないライブラリなので、**生成する VBA は遅延バインディング**にする（変数は `Object`、参照設定は不要）。
  * **作成:** `new Scripting.FileSystemObject()` / `new Scripting.Dictionary()` / `new VBScript.RegExp()` と書く。正規表現は、リテラル `/abc/i` でも作れる（§2.8）。VBA には `CreateObject("Scripting.FileSystemObject")` などとして出力する。これ以外の型（`File`、`TextStream` など）は `new` で作れない。
  * **`createObject` の型:** `createObject("Scripting.FileSystemObject")` のように、この 3 つの ProgID を文字列リテラルで書いた `createObject` は、`object` ではなくその型になる（大文字小文字は区別しない）。メンバーの補完と型チェックが効く。ProgID を変数で渡した場合や、ほかの ProgID は従来どおり `object`。
  * **列挙値:** `forReading` / `forWriting` / `forAppending`（`IOMode`）、`tristateTrue` / `tristateFalse` / `tristateUseDefault`（`Tristate`）、`windowsFolder` / `systemFolder` / `temporaryFolder`（`SpecialFolderConst`）を使える。参照設定が無いと VBA には定数が無いため、VBA には数値で出力する（`fso.openTextFile(path, forReading)` は `fso.OpenTextFile(path, 1&)`）。属性（`attributes`）と比較方法（`compareMode`）には VBA の定数（`vbReadOnly`、`vbTextCompare` など）を使う。
  * **コレクション:** `folder.files` / `folder.subFolders` / `RegExp.execute` の結果 / `Dictionary`（キー）は `for...of` と §4.4 のメソッドで列挙できる。
  * **辞書:** キーと値の辞書には、通常は `Map<K, V>`（§13.3）を使う。`Scripting.Dictionary` 型は、`CreateObject("Scripting.Dictionary")` をそのまま使う既存のコードのためにある（値は `any`。`d[key] = value` で設定し、`d(key)` / `d.item(key)` で読む）。
  * **手書き VBA の取り込み（§14.7.1）:** `Dim fso As New FileSystemObject`、`As Dictionary`、`New RegExp`、`ForReading` などは、これらの型と列挙値に変換する。
  * デバッグ実行での扱いは §14.10.5。
* **ADO の Stream:** `ADODB`（`Stream` と列挙型 `StreamTypeEnum`・`SaveOptionsEnum`・`StreamReadEnum`・`StreamWriteEnum`・`LineSeparatorEnum`）の型定義も同梱する。文字コードを指定してテキストを読み書きする（`charset` に `"utf-8"`・`"shift_jis"` などを設定する）のに使う。`Scripting` と同じく遅延バインディングで、`new ADODB.Stream()` / `createObject("ADODB.Stream")`（その型になる）で作る。列挙値（`adTypeBinary`・`adTypeText`・`adSaveCreateOverWrite`・`adReadLine` など）は数値で出力する。RAS標準ライブラリの `fs.readText` / `fs.writeText`（§15.4.4）はこれを使っているので、ふつうはそちらを使う。

#### 15.3.1 名前の綴り

Excel / VBA / Office のタイプ ライブラリは、メンバー名を PascalCase（`Cells`、`ScreenUpdating`）で定義している。RAS のソースでは、JavaScript の命名規則に合わせて次のように参照する。補完・クイック情報・診断メッセージもこの綴りで表示する。

| 対象 | RAS での綴り | 例 |
|---|---|---|
| プロパティ・メソッド | camelCase | `ws.cells(r, 1).value`、`application.screenUpdating`、`range.interior.color` |
| グローバルのオブジェクト・関数 | camelCase | `application`、`thisWorkbook`、`activeSheet`、`worksheets`、`msgBox(...)`、`left(s, 1)`、`debug.print(...)`、`err.number` |
| 型（インターフェイス・列挙型）・名前空間 | PascalCase のまま | `Excel.Worksheet`、`XlCalculation`、`VBA.ErrObject` |
| 列挙型の定数 | タイプ ライブラリのまま | `xlUp`、`vbCrLf`、`msoTrue` |

* **変換規則:** 先頭の大文字の並びを 1 語として小文字にする。次の語が続く場合、その語の頭文字は大文字のまま残す。`Value` → `value`、`VBProject` → `vbProject`、`RGB` → `rgb`、`UBound` → `uBound`、`CStr` → `cStr`、`FormulaR1C1` → `formulaR1C1`。
* **キーワードと重なるグローバル:** 変換後の名前が RAS のキーワードになるグローバルは、VBA の綴りのまま使う（`Switch(...)`）。メンバーは `.` の後に書くためキーワードと重なってよい（`range.delete()`、`ws.select()`）。
* **生成する VBA:** タイプ ライブラリの綴りで出力する（`ws.Cells(r, 1).Value`）。型のない値（`any` / `object`）のメンバーも、同梱の型定義に同じ名前のメンバーがあればその綴りで出力する（`activeSheet.cells(1, 1)` → `ActiveSheet.Cells(1, 1)`）。
* **VBA の綴りで書いた場合:** VBA は大文字小文字を区別しないため、`ws.Cells(r, 1).Value` と書いても同じメンバーとして解決する。ただし警告（`W0304`）を出す。`ras check --fix` とエディタのクイックフィックスが camelCase に書き換える。
* **プロジェクトが宣言した名前はそのまま:** シートのコード名（`Sheet1`）と `types/*.d.ras` で宣言した名前は、書かれたとおりに参照し、そのまま出力する。変換するのは同梱の型定義の名前だけである。
* **同梱の型定義の書き方:** `.d.ras` 自体はタイプ ライブラリの綴りで書く（`ras typegen` の出力と同じ形）。コレクションの要素の型は、型引数で表す（`interface Sheets<T>`）。型引数を省略したホスト型は、既定の型引数があればそれ（`Excel.Sheets` は `Excel.Sheets<Excel.Worksheet | Excel.Chart>`。§2.6.5）、なければ要素が `object` になる。タイプ ライブラリが Object / Variant を返すメンバーでも、値の型が決まっているものはユニオン型で書く（§2.6.5）。

#### 15.3.2 ファイル番号を使うファイル操作

VBA の `Open` / `Close` / `Print #` / `Write #` / `Input #` / `Line Input #` / `Get` / `Put` / `Seek` / `Lock` / `Unlock` / `Width #` / `Name` / `Reset` は、独自の構文を持つステートメントで、関数として呼べない。RAS では、これらを組み込みの関数として書く。名前と引数の順は、同じものを関数にした VB.NET の `Microsoft.VisualBasic.FileSystem`（`FileOpen`・`PrintLine`・`LineInput` など）に合わせている。生成する VBA には元のステートメントを出力する。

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

**出力VBAコード（抜粋）:**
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

| RAS | VBA | 説明 |
|---|---|---|
| `fileOpen(n, path, mode, access?, share?, recordLength?)` | `Open path For mode [Access …] [Lock …] As #n [Len = …]` | ファイルを開く。`mode` は `forInput` / `forOutput` / `forAppend` / `forBinary` / `forRandom`（`FileIO.OpenMode`）、`access` は `accessRead` / `accessWrite` / `accessReadWrite`（`FileIO.OpenAccess`）、`share` は `lockShared` / `lockRead` / `lockWrite` / `lockReadWrite`（`FileIO.OpenShare`）。指定しないときは `accessDefault` / `lockDefault`（後ろの引数を書くための埋め草） |
| `fileClose(n1, n2, …)` / `fileClose()` | `Close #n1, #n2` / `Close` | 閉じる。引数なしはすべて閉じる |
| `reset()` | `Reset` | すべて閉じる |
| `printLine(n, a, b, …)` | `Print #n, a; b` | 値を続けて書き、改行する（`printLine(n)` は空の行） |
| `print(n, a, b, …)` | `Print #n, a; b;` | 値を続けて書き、改行しない |
| `writeLine(n, a, b, …)` | `Write #n, a, b` | `,` 区切りで書き、改行する（文字列は `"` で囲む。`Input #` で読める形式） |
| `write(n, a, b, …)` | `Write #n, a, b,` | 同上、改行しない |
| `input(n, v1, v2, …)` | `Input #n, v1, v2` | `,` 区切りの値を変数に読む |
| `lineInput(n)` | `Line Input #n, v` | 1 行を読んで返す（`string`） |
| `inputString(n, count)` | `Input$(count, #n)` | `count` 文字を読んで返す |
| `fileGet(n, v, record?)` | `Get #n, record, v` | `forBinary` / `forRandom` のファイルから変数に読む |
| `filePut(n, value, record?)` | `Put #n, record, value` | `forBinary` / `forRandom` のファイルに書く |
| `seek(n)` / `seek(n, position)` | `Seek(n)` / `Seek #n, position` | 次に読み書きする位置（バイトまたはレコード、1 始まり）を返す / 移す |
| `lock(n, from?, to?)` / `unlock(n, from?, to?)` | `Lock #n, from To to` / `Unlock …` | ほかのプロセスからの読み書きを禁止する / 解除する |
| `fileWidth(n, width)` | `Width #n, width` | 1 行の幅（`Print #` で折り返す桁数。0 は無制限） |
| `rename(oldPath, newPath)` | `Name oldPath As newPath` | ファイル・フォルダーの名前を変える（移動する） |

* **ファイル番号を使う関数:** `freeFile()`・`eof(n)`・`lof(n)`・`loc(n)`・`fileAttr(n, 1)` は VBA 標準関数のまま使う（§15.3.1 の camelCase）。`fileAttr(n, 1)` の値は `FileIO.OpenMode` の値と同じ（`fileAttr(n, 1) == forBinary`）。
* **ファイル番号を使わない関数:** `dir`・`kill`・`fileCopy`・`fileLen`・`fileDateTime`・`getAttr` / `setAttr`・`mkDir`・`rmDir`・`chDir`・`chDrive`・`curDir` は、VBA 標準関数として呼ぶ（`kill(folder + "\\*.tmp")`、`dir(path, vbDirectory)`）。
* **定数の引数:** `fileOpen` のモード・アクセス・ロックは、VBA の `Open` 文のキーワードになるため、定数を直接書く（変数や式はエラー `E0416`）。`FileIO` の列挙型は VBA に無いため、値として使ったとき（比較など）は数値で出力する。
* **書き込む値:** `print` / `printLine` は、値を `${}` と同じ規則で文字列にしてから書く（VBA の `Print #` と違い、数値の前後に空白を入れない。`true` は `true`）。`write` / `writeLine` は値をそのまま渡すので、VBA の `Write #` の形式になる（文字列は `"…"`、真偽値は `#TRUE#`、日付は `#2024-01-31#`）。書けるのは数値・文字列・真偽値・日付（`any` を含む）で、オブジェクトや配列はエラー（`E0381`）。
* **読み込み先:** `input` と `fileGet` の読み込み先は変数・フィールド・配列の要素（`byref` の引数と同じ規則。リテラルや式は `E0406`）。VBA の `Input #` / `Get` は変数にしか読めないため、フィールドや要素に読むときは一時変数に読んでから代入する。`fileGet` / `filePut` で扱えるのは、数値・文字列・真偽値・日付の変数と、その 1 次元配列（配列は要素の数だけ読み書きする）。`filePut` に式を渡すと、式の型の一時変数に入れてから書く（バイト数が RAS の型で決まるように。`filePut(f, 1)` は `Long` の 4 バイト）。
* **デバッグ実行:** Excel のないデバッグ実行・テスト・プレイグラウンドでは、ランタイム（`ras-scripting.js`）がファイル番号の表を持ち、日本語版 Windows の VBA と同じ形式で読み書きする（テキストは ANSI（Shift_JIS）と CR LF、`Write #` の形式、`Get` / `Put` のバイト列、`forRandom` の文字列の長さ（2 バイト））。エラーも VBA の番号（52 ファイル番号が不正、53 ファイルが見つからない、54 モードが不正、55 既に開かれている、59 レコード長が不正、62 ファイルの終わり、63 レコード番号が不正、67 ファイルが多すぎる、75 パス名が無効）。`lock` / `unlock` は開いているかだけを確かめ、ロックはしない。`Get` / `Put` の `Variant` とオブジェクトには対応していない（エラー 445）。
* **手書き VBA の取り込み（§14.7.1）:** これらのステートメントは上の関数に変換する（`Open p For Input As #1` → `fileOpen(1, p, forInput)`、`Line Input #1, s` → `s = lineInput(1)`、`Input(5, #1)` → `inputString(1, 5)`）。`Print #` の `,`（次のタブ位置）・`Spc` / `Tab` は変換しない（TODO として残す）。

#### 15.3.3 `Like` 演算子と `Null`（`like` / `dbNull`）

VBA の `Like` 演算子と `Null` は、関数でも変数でもないキーワードである。RAS では、組み込みの関数 `like` と定数 `dbNull` として書く。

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

* **`like(text: string, pattern: string): boolean`:** `text Like pattern` を出力する。パターンは VBA のもの: `?` は任意の 1 文字、`*` は 0 文字以上、`#` は数字 1 文字、`[abc]` / `[a-z]` は並べた文字（範囲）のどれか 1 文字、`[!abc]` はそれ以外の 1 文字。`[*]`・`[?]`・`[#]`・`[[]` はその文字自身。生成するモジュールは `Option Compare Binary` なので、大文字小文字・全角半角を区別する（区別しない比較は `like(s.toUpperCase(), "A*")` のように揃えてから行う）。パターンが正しくない（`[` が閉じていない、範囲が逆順）ときは実行時エラー 93。プロジェクトが `like` という名前の関数を宣言していれば、そちらが優先される。
* **`dbNull`（`any`）:** VBA の `Null` を出力する。データベースのフィールドやコントロールの値に `Null` を入れるとき、`Null` を返すときに使う。値が `Null` かどうかは `isNull(v)` で確かめる。
  * RAS の `null` は `Null` ではない: `any` に入れると `Empty`、オブジェクト型では `Nothing` になる（§13.2）。`v == null` と `v ?? x` は、`Empty`・`Nothing`・`Null` のどれも値なしとして扱う（`RAS_IsNullish`）。
  * `dbNull` はオブジェクトではないので、`any` への代入は `Set` の判定（`RAS_Assign`）をせずに `v = Null` と出力する。`Null` を数値・文字列などの型の変数に入れると、VBA と同じく実行時エラー 94（Null の使い方が不正です）になる。テンプレート文字列・`+` での文字列化は空文字列（`RAS_Str`）。
  * **`==` / `!=` での比較:** `any` どうしの `==` / `!=` は VBA の `=` / `<>` になる。片方が `Null` だと結果も `Null` で、`if` / `while` / `for` / `?:` の条件そのものなら `==` も `!=` も偽（どちらの分岐にも入らない側になる）、変数に入れる・`&&` / `||` で使う・返すと実行時エラー 94 になる。片方が `dbNull` そのもの、または関数の中で `dbNull` を入れている変数（同じ関数で `isNull()` で確かめている変数は除く）を `==` / `!=` で比べると警告（`W0314`）。`isNull(v)` で確かめる。
* **デバッグ実行（§14.10）:** `like` はランタイムが同じ規則で判定する。`dbNull` は `Empty`（`null`）とは別の専用の値で、`isNull(dbNull)` は `true`、`isEmpty(dbNull)` は `false`、`typeName(dbNull)` は `"Null"`、`varType(dbNull)` は `1`（`vbNull`）。`==` / `!=` は VBA と同じく、条件そのものなら偽、値として使うと実行時エラー 94（`$rt.eqCond` / `$rt.eqValue`）。Excel に接続した実行では COM に `Null`（`VT_NULL`）として渡し、Excel 互換レイヤーではセルへの代入を空のセルにする（Excel と同じ）。COM から受け取った `Null` は、これまでどおり `null`（`Empty`）として読む。

### 15.4 文字列・配列・パス・ファイル・CSV・JSON・XML・時間の計測（RAS標準ライブラリ）

#### 15.4.1 文字列

拡張メソッド（`ras_text`。インポートなしで使える。§3.2.4）と、組み込みの `split` / `trim` の引数。

| メンバー | 内容 |
|---|---|
| `s.width(): int` | 半角を 1、全角を 2 と数えた幅（Shift_JIS のバイト数と同じ。固定長のテキストの桁に使う） |
| `s.leftWidth(n)` / `s.rightWidth(n)` | 先頭・末尾から幅 `n` に収まる部分（全角の文字の半分だけが収まるときは含めない） |
| `s.midWidth(start, n = -1)` | 幅で数えた位置 `start`（0 から）から、幅 `n` に収まる部分（`n` を省くと末尾まで） |
| `s.toValue(): any` | 内容に合う型の値: `"TRUE"` / `"FALSE"` は真偽値、数値（全角の数字・桁区切りも）は `double`、日付は `date`、それ以外は元の文字列 |
| `s.countMatchChars(other): int` | 共通する文字の数（順序を問わず、同じ文字は両方にある数だけ） |
| `s.longestCommonSubsequence(other): string` | 最長共通部分列 |
| `s.split(re)` | 正規表現（`/\s*,\s*/`）に一致するところで区切る（`RAS_SplitRegExp`。`global` に関係なくすべて）。JavaScript と違い、キャプチャ グループに一致した部分は結果に入れない。空の文字列は空の配列（`split(",")` と同じく VBA の `Split` に合わせる） |
| `s.trim(chars)` / `trimStart(chars)` / `trimEnd(chars)` | 両端・先頭・末尾から `chars` に含まれる文字を取り除く（`RAS_TrimChars`。`"　 x 　".trim("　 ")`）。引数がなければ VBA の `Trim$` と同じく半角の空白だけ |

* **幅:** 半角は ASCII の文字（`U+0000`〜`U+007E`）と半角カタカナ・句読点（`U+FF61`〜`U+FF9F`）。サロゲートペアは 2。
* **`toValue`:** `StrConv(s, vbNarrow)` に `IsNumeric` / `IsDate` を当てて決める（日本語版 Windows の地域の設定で読む）。空の文字列は空の文字列のまま。

#### 15.4.2 配列

拡張メソッド（`ras_array`。インポートなしで使える）。

* **`xs.unique(): T[]`:** 重複を取り除いた新しい配列（最初に現れた順。`includes` と同じく `==` で比べる）。
* **`m.flat(): T[]`:** 2 次元配列を、行ごとに左から並べた 1 次元の配列にする（`range.toArray().flat()`）。

#### 15.4.3 パス（`path`）

`import * as path from "path";` で使う（`RAS_Path`）。パスの文字列だけを扱い、ファイルには触らない。区切りは `\` と `/` のどちらも受け付け、つなぐときは `\`。

* **`path.join(...parts)`:** 間の区切りを 1 つにしてつなぐ（空の部分は飛ばす。`path.join("C:\\data", "2026", "売上.xlsx")`）。
* **`path.basename(p, ext = "")` / `path.dirname(p)` / `path.extname(p)`:** 最後の部分（`ext` で終わるなら取り除く）、それを除いたフォルダー（区切りがなければ `"."`、`C:\売上.xlsx` なら `C:\`）、拡張子（`.` から。`.gitignore` は `""`）。末尾の区切りは無視する。
* **`path.root(p)`:** ルート（`"C:\\"`、`"\\\\server\\share\\"`、`"\\"`、相対パスは `""`）。
* **`path.sep`:** `"\\"`。

#### 15.4.4 ファイルとフォルダー（`fs`）

`import * as fs from "fs";` で使う（`RAS_Fs`。`Scripting.FileSystemObject` を 1 つ作って使い回す）。

* **`fs.exists(p)` / `fs.isFile(p)` / `fs.isDirectory(p)`:** あるか / ファイルか / フォルダーか。
* **`fs.list(dir, hidden = false): string[]`:** 直下のフォルダーとファイルのパス（フォルダーが先）。
* **`fs.walk(dir, pattern = "*", directories = false, files = true, hidden = false): string[]`:** サブフォルダーも含めて、名前が `pattern` に一致するファイル（`directories` でフォルダーも）のパス。`pattern` はワイルドカード（`like` のパターン。大文字小文字を区別しない）か正規表現。
* **隠れたもの:** `hidden` が `false`（既定）なら、隠しファイル・システムファイル（属性）、`.` で始まる名前、Office のロックファイル（`~$`）を除き、隠しフォルダーの中も探さない。
* フォルダーがなければ `list` / `walk` は空の配列。

**文字コードを指定したテキスト ファイルの読み書き:** `Scripting.FileSystemObject` の `TextStream` と `Open` 文（§15.3.2）は ANSI（日本語版 Windows では Shift_JIS）か UTF-16 しか扱えないので、`ADODB.Stream`（§15.3）で読み書きする。

```typescript
import * as fs from "fs";

export function convert(src: string, dest: string) {
    const text = fs.readText(src);                        // 文字コードを判定して読む（BOM → UTF-8 → Shift_JIS）
    fs.writeText(dest, text, "shift_jis");                // Shift_JIS で書く
    fs.writeText(dest + ".txt", text, "utf8bom");         // BOM 付きの UTF-8
    fs.writeText(dest + ".log", "追記\r\n", append: true); // 末尾に足す（BOM は書かない）
    for (const line of fs.readLines(src, "utf8")) {      // 行の配列（改行は CR LF・LF・CR）
        debug.print(line);
    }
    debug.print(fs.detectEncoding(src));                  // "utf8bom" / "utf8" / "cp932" / "utf16le" / "utf16be"
}
```

* **`fs.readText(p, encoding = "auto"): string`:** ファイル全体を読む。先頭の BOM は取り除き、改行はファイルのまま。ファイルがなければエラー 53。
* **`fs.writeText(p, text, encoding = "utf8", append = false)`:** ファイルを作り直して書く（`append` なら末尾に足す。足すときは BOM を書かない）。改行は `text` のまま。表せない文字は `?` になる。
* **`fs.readLines(p, encoding = "auto"): string[]` / `fs.writeLines(p, lines, encoding = "utf8", newline = "\r\n", append = false)`:** 行の配列で読み書きする。`readLines` は CR LF・LF・CR のどれでも区切り、最後の改行の後ろの空の行は含めない。`writeLines` は各行の後ろに `newline` を付ける。
* **`fs.detectEncoding(p): string`:** BOM があれば `"utf8bom"` / `"utf16le"` / `"utf16be"`、なければ UTF-8 として正しいバイト列（ASCII だけのもの・空のファイルも）なら `"utf8"`、それ以外は `"cp932"`。
* **`fs.encodingName(name): string`:** 文字コードの名前を決まった名前にする（下の表）。ほかの名前は小文字にして返す。
* **文字コードの名前**（大文字小文字・`_` と `-` は区別しない。名前は xljs の `encoding` と同じ）:

  | 名前 | 別名 | 読むとき | 書くとき |
  |---|---|---|---|
  | `"auto"` | `""` | BOM、UTF-8 として正しいか、で判定し、どちらでもなければ Shift_JIS | `"utf8"` と同じ |
  | `"utf8"` | `"utf-8"` | BOM はあってもなくてもよい | BOM なし |
  | `"utf8bom"` | `"utf-8-bom"`・`"utf-8-sig"` など | `"utf8"` と同じ | BOM 付き |
  | `"cp932"` | `"shift_jis"`・`"sjis"`・`"windows-31j"`・`"ms932"` など | Shift_JIS（Windows の拡張文字を含む CP932） | 同左 |
  | `"eucjp"` | `"euc-jp"` | EUC-JP | 同左 |
  | `"iso2022jp"` | `"iso-2022-jp"`・`"jis"` | JIS（ISO-2022-JP） | 同左 |
  | `"utf16le"` | `"utf-16"`・`"unicode"` | UTF-16 LE（BOM はあってもなくてもよい） | BOM 付き |
  | `"utf16be"` | `"utf-16be"`・`"unicodeFFFE"` | UTF-16 BE（同上） | BOM 付き |

  ほかの名前は `ADODB.Stream` の `charset` にそのまま渡す（`"big5"`、`"iso-8859-1"` など。Windows のレジストリの `MIME\Database\Charset` にある名前）。
* **VBA:** `RAS_Fs` の `RAS_ReadText` などに出力する。ファイルはバイナリの `ADODB.Stream` に読み込み、BOM と UTF-8 として正しいかを `Byte` の配列で調べてから、`charset` を設定したテキストのストリームで読む。書くときは、テキストのストリームに書いたものをバイナリにして、ADO が付けた BOM を除いて保存する（`SaveToFile` は上書き。`append` はファイルの中身の後ろに足してから保存する）。

#### 15.4.5 CSV（`csv`）

`import * as csv from "csv";` で使う（`RAS_Csv`）。表は 2 次元配列（行 × 列）で受け渡す（`range.toArray()` / `range.fromArray()` と同じ形。§9.2.1）。

```typescript
import * as csv from "csv";

export function importSales(src: string) {
    const rows = csv.read(src, cast: true);                    // 文字コードは判定する。数値・日付・TRUE/FALSE に変換
    Sheet1.range("A1").fromArray(rows);
    const data = Sheet1.range("A1").currentRegion.toArray();
    csv.write(src + ".out.csv", data);                         // BOM 付き UTF-8（Excel で開いても化けない）
    csv.write(src + ".sjis.csv", data, "shift_jis");
    const tsv = csv.stringify(data, delimiter: "\t");          // タブ区切りの文字列
    const back = csv.parse(tsv, delimiter: "\t");              // any[][]
    debug.print(back.rows, back.cols);
}
```

* **`csv.parse(text, delimiter = ",", cast = false, trim = false, skipEmptyLines = true, comment = ""): any[][]`:** CSV の文字列を 2 次元配列にする。引用符（`"`）で囲んだ値は区切り文字・改行・`""`（引用符 1 つ）を含められる。閉じる引用符の後ろから区切り文字までの文字は、そのまま値に続ける。改行は CR LF・LF・CR のどれでもよい。列の数がそろっていない行は、足りない列を `""`（`cast` なら `null`）で埋める。`trim` は値の前後の空白を取り除き、`skipEmptyLines` は空の行を飛ばし、`comment`（`"#"` など）はその文字列で始まる行を飛ばす。先頭の BOM（`U+FEFF`）は取り除く。区切り文字は、引用符と改行以外の 1 文字。
* **`cast`（`csv.castValue(s)`）:** 空の値は `null`、`TRUE` / `FALSE`（大文字小文字を問わない）は真偽値、数値（`1,234` のような 3 桁ごとの桁区切り・指数も）は `int`（小数点・指数がなく 9 桁まで）か `double`、日付（`2026/4/1`・`2026-04-01`・`2026/4/1 9:30`・`2026/04/01 09:30:15`）は `date`、ほかは文字列のまま。先頭が 0 の数字（`007`。コード）と 16 桁以上の数字は、桁が変わらないように文字列のまま。引用符で囲んだ値も変換する（Excel で開くときと同じ）。
* **`csv.stringify(rows: T[][], delimiter = ",", newline = "\r\n", quoteAll = false): string`:** 2 次元配列を CSV にする。各行の後ろに `newline` を付ける（空の配列は `""`）。値は `csv.formatValue(v, delimiter, quoteAll)` で書く: `null` は空、真偽値は `TRUE` / `FALSE`、日付は `2026/04/01`（時刻があれば `2026/04/01 09:30:00`）、セルのエラー値は `#N/A` など、ほかは `${v}` と同じ。区切り文字・引用符・改行を含む値（`quoteAll` ならすべての値）は引用符で囲み、中の引用符は `""` にする。
* **`csv.read(p, encoding = "auto", …)` / `csv.write(p, rows, encoding = "utf8bom", …, append = false)`:** ファイルを読んで `parse` する / `stringify` して書く。文字コードは §15.4.4 の名前。書く既定は BOM 付きの UTF-8（Excel がダブルクリックで開いても文字化けしない）で、Excel の「CSV（コンマ区切り）」と同じ Shift_JIS にするなら `"shift_jis"`。

#### 15.4.6 JSON（`json`）

`import * as json from "json";` で使う（`RAS_Json`）。

```typescript
import * as json from "json";

export function loadSettings(p: string): string {
    const v = json.read(p);                                    // 文字コードは判定する
    if (!json.isMap(v)) return "";
    const settings = v as Map<string, any>;                    // オブジェクトは Map<string, any>
    const items = settings.get("items") as any[];              // 配列は any[]（0 始まり）
    debug.print(items.length, json.get(v, "items[0].name"), json.get(v, "owner.mail") ?? "（なし）");
    settings.set("updated", now());
    json.write(p, settings);                                   // 字下げ 2、BOM なしの UTF-8
    return json.stringify(settings);                           // 1 行の JSON
}
```

* **`json.parse(text): any`:** 値の対応は、オブジェクト → `Map<string, any>`（`Scripting.Dictionary`。キーの順を保つ。同じキーが 2 度あれば後のもの）、配列 → `any[]`（0 始まり）、数値 → `int`（小数点・指数がなく 9 桁まで）か `double`、文字列（`\uXXXX` などのエスケープも）・真偽値はそのまま、`null` → `null`（`Empty`）。構文の誤りは、行と列と、その位置の文字を付けたエラー（`throw new Error(…)` と同じ番号）。先頭の BOM は飛ばす。
* **取り出し:** 値は `any` なので、`as Map<string, any>` / `as any[]` で型を付けて使う（`instanceof` では `Map` を絞り込めないため、オブジェクトかどうかは `json.isMap(v)`、配列かどうかは `isArray(v)` で確かめる）。`json.get(v, path)` は、キーを `.` でつなげ、配列の要素を `[0]` か `.0` で書いた位置の値を返す（途中が無ければ `null`。`json.get(v, "items[1].price") ?? 0`）。2 次元配列（`range.toArray()` など）は行と列の 2 つの添字で指定する（`json.get(table, "[1][2]")`）。範囲の外の添字（`int` に収まらないものも）と 3 次元以上の配列は `null`。
* **`json.stringify(value, indent = 0): string`:** `Map<K, V>` と `Scripting.Dictionary` はオブジェクト（キーは文字列にする）、配列（1 次元・配列の配列・`Collection`）は配列、2 次元配列（`T[][]`・`range.toArray()`・複数セルの `range.value`・`redim` の 2 次元）は行の配列の配列、文字列・数値・真偽値はそのまま、日付は `"2026-04-01"`（時刻があれば `"2026-04-01T09:30:00"`。ローカルの時刻で、時差は付けない）、`null`・`dbNull`・`Nothing`・セルのエラー値は `null`。`indent` に空白の数を指定すると、改行して字下げする。構造体・クラスのインスタンスなど、ほかのオブジェクトはエラー（型名を示す）。文字列は `"`・`\`・制御文字・`U+2028`/`U+2029` をエスケープし、日本語などはそのまま書く。
* **`json.read(p, encoding = "auto"): any` / `json.write(p, value, indent = 2, encoding = "utf8")`:** ファイルを読んで `parse` する / `stringify` して書く（末尾に改行を付ける）。
* **VBA:** 読み込みは再帰下降で、文字列は `InStr` で区切りまで飛ばして取り出す。書き出しは、部分の文字列を配列（足りなくなると倍にする）にためて最後に `Join` する（長い JSON でも `&` の繰り返しで遅くならない）。

#### 15.4.7 XML（`xml`）

`import * as xml from "xml";` で使う（`RAS_Xml`）。MSXML を使わず、RAS で解析・書き出しする（デバッグ実行・テストでも同じ結果になる）。文書は `xml.XmlNode` の木で表す。

```typescript
import * as xml from "xml";

export function readOrders(p: string) {
    const root = xml.read(p);                                    // 根の要素。文字コードは BOM・XML 宣言で決める
    for (const order of root.elements("order")) {               // 子の要素
        debug.print(order.attr("id"), order.childText("customer/name"), order.element("total").text);
    }
    debug.print(root.descendants("item").length);               // 子孫の要素

    const doc = xml.element("orders");                           // 新しい文書
    const o = doc.addElement("order").setAttr("id", "A-1");
    o.addElement("name", "りんご & みかん");                      // & などは書き出すときに &amp; になる
    o.addComment("メモ");
    xml.write(p + ".out.xml", doc);                              // <?xml version="1.0" encoding="UTF-8"?> と字下げ 2
    debug.print(xml.stringify(doc, 0));                          // 1 行
}
```

* **`XmlNode`:** `type`（`"element"`・`"text"`・`"cdata"`・`"comment"`）、要素の `name`（接頭辞があれば `ns:item`）・`attributes`（`Map<string, string>`。書かれた順）・`children`（子の節の配列の写し）・`childCount`、文字列・CDATA・コメントの `value`、`isElement`。
  * **属性:** `attr(name, fallback = "")`、`hasAttr(name)`、`setAttr(name, value)`（この節を返す）、`removeAttr(name)`。
  * **文字列:** `text` は子孫の文字列と CDATA をつないだもの（コメントは含めない。要素でない節では `value`）。代入すると、子をその文字列 1 つにする。`childText(path, fallback = "")` は `element(path).text`（要素が無ければ `fallback`）。
  * **探す:** `elements(path = "*")` は子の要素の配列、`element(path)` はその最初（無ければ `null`）。`path` は `/` でつないで孫以下も指定できる（`"order/item"`）。`descendants(name = "*")` は子孫の要素を文書の順に返す。`"*"` はどの名前にも一致し、接頭辞の無い名前は接頭辞を除いた名前とも比べる（`"item"` は `<ns:item>` にも一致する。名前空間の URI は見ない）。
  * **変える:** `addElement(name, text = "")`（足した要素を返す）、`addText(text)`・`addCData(text)`・`addComment(text)`・`append(node)`（この節を返す）、`remove(node)`（取り除いたら `true`）。
* **`xml.element(name, text = ""): XmlNode`:** 要素を作る（新しい文書の根、あとで `append` する要素）。
* **`xml.parse(text): XmlNode`:** 解析して根の要素を返す。XML 宣言・`<!DOCTYPE>`（内部サブセットも）・処理命令・根の外のコメントは読み飛ばす。実体参照 `&lt;` `&gt;` `&amp;` `&quot;` `&apos;` と文字参照 `&#…;` / `&#x…;` は文字に戻す（ほかの実体参照と、Unicode の範囲（`0x10FFFF`）を超える文字参照はそのまま残す）。空白（改行・字下げ）だけの文字列の節は捨てる。終わりのタグが合わないなどの誤りは、行と列を付けたエラー。
* **`xml.stringify(node, indent = 2, declaration = false, encoding = "utf8"): string`:** 書き出す。`indent` は字下げの空白の数（0 なら改行しない）。文字列・CDATA を子に持つ要素の中は、文字列が変わらないように字下げしない（`<name>a<b>b</b>c</name>` は 1 行）。子の無い要素は `<a/>`。文字列の `&` `<` `>`、属性の値の `"` と改行・タブは参照にする。`declaration` なら先頭に XML 宣言（`encoding` は `encoding` の名前: `UTF-8`・`Shift_JIS`・`EUC-JP`・`ISO-2022-JP`・`UTF-16`）を付ける。
* **`xml.read(p, encoding = "auto"): XmlNode`:** `encoding` が `"auto"` なら、BOM、XML 宣言の `encoding`（`Shift_JIS` など）、UTF-8 として正しいか、の順に文字コードを決める。
* **`xml.write(p, node, indent = 2, encoding = "utf8")`:** XML 宣言を付けて書く。
* **VBA:** `XmlNode` はクラス モジュール（子は容量を倍にしていく配列に持ち、`children` はその写しを返す）、関数は `RAS_Xml` に出力する。

#### 15.4.8 時間の計測（`console.time` / `timeLog` / `timeEnd`）

```typescript
console.time("集計");
// …
console.timeLog("集計");     // 集計: 125.0ms（続けて計る）
console.timeEnd("集計");     // 集計: 310.0ms（終わる）
```

* ラベルを省くと `"default"`。`console.time` から経った時間を「ラベル: 12.3ms」の形でイミディエイト ウィンドウ（`Debug.Print`。デバッグ実行ではデバッグ コンソール）に書く。`timeEnd` はそのラベルを終わらせる。始めていないラベルは「Timer 'ラベル' does not exist」。
* VBA はランタイムの `RAS_ConsoleTime` / `RAS_ConsoleTimeLog`（`Timer` で計る。分解能は数ミリ秒。0 時をまたいでも計れる）。


---

## 16. エディタ支援（IntelliSense）とドキュメントコメント

### 16.1 ドキュメントコメント（JSDoc 形式）

ドキュメントコメントは JSDoc 形式（`/** ... */`）とする。

```typescript
/**
 * 指定列の最終行を返す。
 *
 * 空の列では `1` を返す。
 * @param col 列番号（1 始まり。Excel の列番号に合わせる）
 * @returns 最終行の行番号
 * @example
 * const last = Sheet1.lastRow(2);
 * @see {@link firstEmptyRow}
 */
export function lastRow(this: Excel.Worksheet, col: int = 1): int { ... }
```

#### 16.1.1 対象

関数・拡張メソッド・クラス・クラスメンバー・インターフェイス・`const` / `let`（モジュールレベル）・`declare` の外部関数・型定義（`.d.ras`）の宣言の直前に書いた `/** */` を、その宣言のドキュメントとして扱う。

#### 16.1.2 対応タグ

| タグ | 用途 |
|---|---|
| （本文） | 概要。1 段落目を要約として補完一覧に、全文をクイック情報に表示する。Markdown を使用可 |
| `@param 名前 説明` | 引数の説明。パラメーター情報で該当引数の説明として表示する |
| `@returns 説明` | 戻り値の説明 |
| `@template T 説明` | ジェネリクスの型パラメータの説明（§2.4） |
| `@throws 説明` | 送出しうるエラー |
| `@example` | 使用例（コードブロックとして表示） |
| `@remarks` | 補足 |
| `@deprecated 説明` | 非推奨。使用箇所に取り消し線と警告を表示する |
| `@see` / `{@link 名前}` | 関連項目へのリンク。`{@link}` はクイック情報内で定義へジャンプできるリンクになる |
| `@since` | 追加されたバージョン |
| `@property` | 型定義（`.d.ras`）の、引数のあるメンバー専用。そのメンバーがメソッドではなく引数のあるプロパティであることを示し、呼び出しの形への代入（`listBox.selected(i) = true`、`ws.cells(1, 2) = v`）を許す（§3.6.3） |
| `@emitAs 名前` | 型定義（`.d.ras`）のプロパティ専用。生成コードでは、そのプロパティの代わりに `名前` のプロパティを参照する。同じ値を返し、より多くの場合に使える後継のプロパティがあるときに使う（`Range.Count` → `CountLarge`。`count` は Long の上限を超える範囲（シート全体の `cells` など）でエラーになるため）。ソースには従来の名前（`count`）を書く |

* JSDoc の型注釈（`@param {string} x` の `{string}`）は無視する。型はコード上の型注釈を正とする。
* `@param` の名前が実際の引数名と一致しない場合は警告する。
* `export` された宣言にドキュメントコメントが無い場合の警告は既定で無効（`ras.toml` の `[lint] require-docs = true` で有効化）。

#### 16.1.3 VBA への出力

* 関数・クラスのドキュメントコメントの要約は、生成 VBA の宣言の直前に `'` コメントとして出力する（コードページで表せない文字は §13.7 の規則で変換）。
* `Public` なプロシージャには `Attribute <名前>.VB_Description = "<要約>"` を出力し、VBE のオブジェクト ブラウザーにも説明が出るようにする。ただし、ライブ同期（§14.6）の `AddFromString` は `Attribute` 行を受け付けないため、ライブ同期では出力しない。`Import` 経由とオフライン書き込み（§14.9）では出力する。
* 通常のコメント（`//`, `/* */`）は、ソースマップで対応が取れる位置に `'` コメントとして出力する（`ras.toml` の `[build] keep-comments`、既定 `true`）。

### 16.2 IntelliSense 機能

VS Code の IntelliSense に相当する機能を、LSP の標準機能として `ras lsp` が提供する。

| 機能 | LSP メソッド | 内容 |
|---|---|---|
| メンバー一覧（補完） | `textDocument/completion`, `completionItem/resolve` | `.` の後に、レシーバの型のメンバー（RAS クラス、Excel 等の COM 型、配列・文字列の組み込みメンバー、コレクションの配列メソッド（§4.4））と適用できる拡張メソッドを表示する。COM 型のメンバーとグローバルは camelCase で表示する（§15.3.1）。`.` 以外の位置では、スコープ内の変数・関数・型・キーワード・スニペットを表示する。引数リストの中では名前付き引数の引数名も表示する（§16.2.1） |
| クイック情報（ホバー） | `textDocument/hover` | RAS 構文のシグネチャ、JSDoc（要約・引数・戻り値・例）、推論された型を表示する |
| パラメーター情報 | `textDocument/signatureHelp` | `(` と `,` で起動し、シグネチャと現在の引数をハイライトし、その引数の `@param` の説明を表示する。RAS が加えたメンバー（`extend`。§9.4.1）にも表示し、RAS が加えた呼び方のあるメンバー（シートの `range`。§9.4.2）は、それをもう 1 つのシグネチャ（オーバーロード）として表示し、引数に合うほう（引数が 3 個以上か、最初の引数が数字）を選ぶ |
| Excel の数式 | 補完・ホバー・パラメーター情報 | `` fx`…` `` の数式の中では、Excel のワークシート関数の補完・シグネチャ・説明を表示する（§2.7） |
| 定義へ移動 / 型定義へ移動 | `textDocument/definition`, `typeDefinition` | ジェネリクスや拡張メソッドも元の定義へ移動する |
| 参照の検索 | `textDocument/references` | |
| 名前の変更 | `textDocument/rename`, `prepareRename` | 変更後の名前が大文字小文字違いの衝突（§13.6）や VBA 予約語に当たる場合は拒否する |
| シンボル一覧 | `textDocument/documentSymbol`, `workspace/symbol` | アウトライン表示、シンボル検索 |
| インレイヒント | `textDocument/inlayHint` | 推論された型、推論されたジェネリクスの型引数、呼び出し側の `byref` 引数（`byref` と表示） |
| セマンティックトークン | `textDocument/semanticTokens` | TextMate 文法で区別できない `byref` 引数・拡張メソッド・COM メンバー等を色分けする |
| 診断 | `textDocument/publishDiagnostics` | §6 のリンタールール、同期時のコンパイルエラー（§14.6） |
| コードアクション | `textDocument/codeAction` | クイックフィックス（VBA の綴りで書かれたホストの名前を camelCase に直す（§15.3.1。その箇所だけ／ファイル内すべて。保存時の `source.fixAll` にも応じる）、未インポートの関数・拡張メソッドの `import` 追加、`byref` 引数へのリテラル渡しを一時変数に置き換える、縮小変換に `as` を追加する等） |
| CodeLens | `textDocument/codeLens` | 最適化の適用状況（インライン展開・一括転送・ループ融合・`DoEvents` 挿入）、「生成 VBA を表示」、単独で起動できる関数の「Excelで実行」「デバッグ実行」、フォームのコードビハインドの先頭の「Excelで実行」「デバッグ実行」（§14.10.7、§14.11.8） |
| フォーマット | `textDocument/formatting`, `rangeFormatting` | `ras fmt` と同じ。ただし整形の前に `ras check --fix` と同じ修正（§6 ルール 14）を適用する |
| 折りたたみ | `textDocument/foldingRange` | |

#### 16.2.1 メンバー一覧の詳細

* **並び順:** 型のメンバーを先に、拡張メソッドを後に表示する。拡張メソッドにはアイコンと `(拡張)` の表示を付ける。
* **未インポートの候補:** プロジェクト内のまだインポートしていないモジュールの `export` された関数・拡張メソッドも候補に出し、確定時に `import` 文を自動で追加する。
* **`any` / `object` 型:** 静的型が無いため、メンバー一覧は表示しない（遅延バインディングになる旨をヒントで示す）。
* **列挙型の定数:** `xlUp` 等の COM 列挙型の定数は、期待される型が列挙型の引数位置で優先的に表示する。
* **名前付き引数:** 宣言のある関数・メソッド・コンストラクタ・拡張メソッド・Excel / VBA のメンバーの引数リストで、引数の先頭（`(` や `,` の直後）にいるとき、まだ指定していない引数の名前を `name:` の形で一覧の先頭に表示し、確定すると `name: ` を挿入する（§3.3）。位置で渡した引数・名前で渡した引数・可変長引数・拡張メソッドの `this` 引数は除く。名前付き引数の後ろでは引数名だけを表示する。`(` と `,` の入力でも一覧を開く（このときは引数名だけを表示する）。
* **デコレータ:** `@` の後に、続く宣言に付けられるデコレータを表示する（関数・`declare module` の関数・クラス・ループで異なる。テストファイルとフォームのコードビハインドで書けないものは除く）。引数を取るもの（`@on` など）は、確定すると `on("")` のように括弧まで挿入し、カーソルを括弧の中に置いて一覧を開き直す。
* **イベント名:** `@on("…")` の文字列の中では、そのファイルで受け取れる `対象.イベント` を表示する（シートのファイルは `Worksheet` とシートのコントロール、`ThisWorkbook` は `Workbook`、フォームのコードビハインドは `UserForm` とコントロール、それに加えてイベントを持つオブジェクトのモジュール変数・クラスのフィールド。§12.2）。`x.on("…")` / `x.addEventListener("…")` の文字列の中では、`x` の型のイベントを表示する（配列・コレクションはその要素のイベント。§12.2.3）。それ以外の文字列とコメントの中では何も表示しない。`@`・`"`・`'` の入力でも一覧を開く。
* **ドキュメントの遅延読み込み:** 一覧の段階では名前と型だけを返し、JSDoc の本文は `completionItem/resolve` で返す。

#### 16.2.2 クイック情報の詳細

* 関数: RAS 構文のシグネチャ、JSDoc、`inline` か、自動展開の対象になったか。
* 変数: 推論された型。出力される VBA の型（例: `int` → `Long`）も併記する。
* 拡張メソッドの呼び出し: 定義モジュールと、出力される VBA の呼び出し形（例: `StrUtil.isBlank(name)`）。
* ジェネリクス: 推論された型引数と、出力される実装名（例: `maxOf__Long`）。
* COM 型のメンバー: 型ライブラリのヘルプ文字列と、Microsoft のリファレンスへのリンク（`@see`）。VBA での綴り（例: `// VBA: Worksheet.Cells`）も併記する。

#### 16.2.3 Excel 等の型定義

* 同梱する Excel / Office / VBA 標準の型定義（`.d.ras`、§15.3）には JSDoc を付ける。JSDoc の内容は、`ras typegen` でタイプライブラリのヘルプ文字列とメンバーの引数名を取り込み、Microsoft のリファレンスページへの `@see` リンクを付けて生成する。リファレンス本文は同梱しない（ライセンス上の理由）。
* `ras typegen` で生成した ADODB 等の型定義にも同じ規則を適用する。

#### 16.2.4 応答性能

* 入力中の不完全なコードでも補完できるよう、パーサーはエラー回復を行い、構文木（ロスレス CST）を常に作る（§17.1）。
* 解析はインクリメンタル計算（§17.1 の `salsa`）で、変更されたファイルと依存先だけを再計算する。
* 目標: 10 万行のプロジェクトで、補完・ホバー・パラメーター情報の応答 50ms 以内（目標値）。
* 最適化（§8〜§10）は IntelliSense の応答経路では実行しない。CodeLens 用の最適化結果はバックグラウンドで計算し、完了後に更新する。

#### 16.2.5 参照の検索・名前の変更の詳細

* **対象:** 関数・メソッド・アクセサ・拡張メソッド・`declare` 関数、クラス・インターフェイス・構造体・列挙型・型エイリアス、フィールド・構造体のフィールド・列挙値、モジュールレベルの変数・定数、ローカル変数・引数（ラムダの引数を含む）。宣言の位置からも、使用箇所からも起動できる。
* **参照に含めるもの:** 式中の名前とメンバー、型注釈・`new`・`as`・`implements` 等の型名、`import { 名前 }`、名前付き引数の引数名、構造体のオブジェクトリテラルのキー、`@onError(関数)` / `@fallback(関数)` の関数名。名前の変更では、引数のドキュメントコメントの `@param 名前` も書き換える。オブジェクトリテラルの省略形 `{ x }` は `{ y: x }`（フィールドの変更）/ `{ x: y }`（変数の変更）に書き換える。
* **まとめて変わるもの:** getter と setter、インターフェイスのメンバーとそれを実装するクラスの同名のメンバー（その先の実装も含む）。
* **インポート時の別名:** `import { a as b }` の `b` の使用箇所からは名前の変更を起動できない（元の宣言から変更すると `import { a2 as b }` になり、`b` の使用箇所はそのまま）。
* **名前を変更できないもの:** 型定義（`.d.ras`）と RAS標準ライブラリの宣言（Excel / VBA の名前）、フォームのコントロール（`forms/<名前>.form.json` で変更する）、`@alias` の無い `declare` 関数（DLL の関数名）、コンストラクタ、`this`、無名のオブジェクト型・タプルのフィールド。
* **拒否する新しい名前:** 識別子でないもの、RAS のキーワード・基本型名、VBA の予約語（§13.6）、`RAS_` で始まる名前、プロジェクト内の他の識別子と大文字小文字だけが異なる名前（§13.6、§6 ルール 6）、同じ範囲で既に宣言されている名前、変更後に別の宣言を隠す・別の宣言に隠される名前（モジュールで Excel / VBA のグローバルとして使っている名前、使用箇所の関数のローカル変数と同じ名前など）。拒否した場合は理由を表示し、何も書き換えない。

#### 16.2.6 セマンティックトークン

* トークンの種類は LSP 標準の `namespace` / `type` / `class` / `enum` / `interface` / `struct` / `typeParameter` / `parameter` / `variable` / `property` / `enumMember` / `function` / `method`。修飾子は標準の `declaration` / `readonly` / `static` / `defaultLibrary`（同梱の型定義の名前：Excel / VBA のメンバーとグローバル）/ `deprecated`（JSDoc に `@deprecated` のある宣言）と、RAS 独自の `byref`（参照渡しの引数）/ `extension`（拡張メソッド）。
* `.` で呼んだ拡張メソッドは `method` に `extension` を付ける。VS Code 拡張は `byref` を下線、`deprecated` を取り消し線で表示する既定の設定を持つ。

#### 16.2.7 未インポートの候補

* 候補にするのは、プロジェクトの他のモジュール（フォームのコードビハインドを除く）の `export` で、そのモジュールのスコープにまだ無い名前。拡張メソッドは `.` の後で、レシーバの型に適用できるものだけを候補にする。
* 確定時の `import` は、同じモジュールからの `import { … }` があればその名前の並びの末尾に、無ければ最後の `import` の次の行（`import` が無ければファイルの先頭）に、プロジェクトのフォルダーからのパス（`src/util`、`src/lib/str`。§12.1.3）で追加する。
* 同じ規則で、`名前が見つかりません`（関数・変数・クラス・列挙型）、`型が見つかりません`、拡張メソッドとしてのメンバーが見つからないエラーに、`import` を追加するクイックフィックスを出す。

---

## 17. 参考実装・採用ライブラリ

選定方針: 単一の静的バイナリにまとめられること、ライセンスが MIT / Apache-2.0 等の寛容なものであること、メンテナンスが継続していること。GPL の実装は設計の参考にとどめ、コードは流用しない。各ライブラリのバージョン・ライセンスは導入時に確認する。

### 17.1 コンパイラ本体（Rust）

| 用途 | 採用 | 理由・備考 |
|---|---|---|
| 字句解析 | `logos` | 高速な字句解析器の生成 |
| 構文木 | `rowan` | rust-analyzer のロスレス CST。空白・コメントを保持するため、フォーマッタ・LSP・JSDoc の取得に向く |
| インクリメンタル計算 | `salsa` | rust-analyzer で使われるクエリベースの増分計算。LSP の応答性能（§16.2.4）の基盤 |
| 構文解析 | 手書きの再帰下降 | 参考: `oxc_parser`（Rust 製の高速な TS パーサー。TS 文法の扱い）、Biome の JS/TS パーサー（`rowan` 系 CST 上でのエラー回復）、rust-analyzer のパーサー（イベント方式でのツリー構築）。RAS は `byref` / `inline` 等の独自構文を持つため、既存の TS パーサーの流用はしない |
| 位置情報の変換 | `line-index` | rust-analyzer 由来。LSP の UTF-16 位置とのバイト位置の相互変換 |
| JSDoc の解析 | 自作 | 参考: oxc の JSDoc 解析の実装 |
| フォーマッタ | 自作（中間表現＋プリンタ方式） | 参考: Biome の `biome_formatter`、Prettier の設計 |
| CLI のエラー表示 | `annotate-snippets` | rustc と同じ形式のソース付きエラー表示 |
| CLI 引数 | `clap` | |
| 設定ファイル | `toml`, `serde` | `ras.toml` |
| ファイル監視 | `notify`, `notify-debouncer-full` | `ras watch` |
| 並列化 | `rayon` | モジュール単位の並列コード生成 |
| コードページ変換 | `encoding_rs` | CP932（Windows-31J 相当の `Shift_JIS`）等への変換と、表現できない文字の検出（§13.7） |
| CRC32 | `crc32fast` | Bridge 側の `RtlComputeCrc32` と同じ CRC-32 で、内容ハッシュを照合する（§14.6） |
| テスト | `insta`（スナップショット）、`proptest`、`cargo-fuzz` | RAS → VBA 出力のスナップショットテスト、パーサーのファジング |

### 17.2 LSP

| 用途 | 採用 | 理由・備考 |
|---|---|---|
| LSP の通信層 | `lsp-server` + `lsp-types` | rust-analyzer の同期型の LSP 基盤。`salsa` と組み合わせたスレッド設計を自前で制御できる |
| 代替案 | `tower-lsp-server` | 非同期（tokio）の高レベルフレームワーク（元の `tower-lsp` のコミュニティフォーク）。`lsp-server` で実装負担が大きすぎた場合の代替 |

### 17.3 オフライン書き込み（§14.9）

Rust で `vbaProject.bin` を**書き込める**ライブラリは見当たらない（`ovba` は読み取り専用）ため、自作した。`vbaProject.bin` の読み書き（CFB・MS-OVBA・モジュールのソース・ユーザーフォームのデザイナ ストレージ）は xljs と共用で、spreadsheet-core の `vba` モジュール（`umya_spreadsheet::vba`）にある。`crates/ras-ovba` に残るのは、バイトを保つ OPC パッケージの操作（`pack` / `unpack`、シートの追加・コピー・削除・名前の変更、空のブックの作成、`.xlsb` の読み取り）と RAS 固有の部分（管理する領域の印、生成したフォームの判定）。

| 用途 | 採用・参考 | 備考 |
|---|---|---|
| OPC（zip）の読み書き | `zip` | 変更しないエントリは再圧縮せず raw コピーする |
| 複合ファイル（CFB）の読み書き | `cfb` | `vbaProject.bin` のストレージ・ストリーム操作 |
| MS-OVBA 圧縮・展開 | 自作（spreadsheet-core の `vba::compression`） | 参考: Kavod.Vba.Compression（C#, MIT）、NetOfficeFw/VbaCompression（C#）、Beakerboy/MS-OVBA-Compression（Python） |
| `vbaProject.bin` の生成手順 | 自作（spreadsheet-core の `vba`） | 参考: Beakerboy/vbaProject-Compiler（Python。ソースから `vbaProject.bin` を生成）、NetOfficeFw/vbamc（C#。`vbaProject.bin` を生成するコンパイラ） |
| 読み取り・テストの検証用 | `ovba`（Rust, 読み取り専用） | 書き出した `vbaProject.bin` を別実装で読み直す相互検証に使う（§14.9.3。spreadsheet-core の `vba` のテストと `crates/ras-ovba` のテスト）。`calamine` の VBA 読み取り部も参考 |
| 検証ツール | oletools（`olevba`, Python） | CI で出力ファイルを解析し、ソース・`dir` ストリームの整合を確認する |
| OPC のパート構成 | 参考: XlsxWriter の `add_vba_project` | `[Content_Types].xml` とリレーションの書き方 |
| ユーザーフォーム（§14.11） | xlflow（Go, MIT）の `internal/vba/userforms` を移植 | FormSpec・検査・MS-OFORMS デザイナストレージの生成と読み取り・画像（`StdPicture`）。xlflow との互換性は持たない（`kind` は `ras.userform` のみ） |
| 仕様 | [MS-OVBA], [MS-CFB], [MS-VBAL], [MS-OFORMS] | 一次資料。実装はこれを正とする |

### 17.4 Windows 連携（ライブ同期 §14.1〜14.8、`ras typegen`）

| 用途 | 採用・参考 | 備考 |
|---|---|---|
| Win32 API・COM | `windows` | 共有メモリ（`CreateFileMappingW`）、ROT（`GetRunningObjectTable`）、`IDispatch`、`ITypeLib` / `ITypeInfo`（`ras typegen`） |
| `IDispatch` の呼び出し | 自作の薄いラッパー | `windows` クレートは低レベル API のみのため、名前による呼び出し（`GetIDsOfNames` → `Invoke`）と `VARIANT` 変換を自作する |
| VBE の操作・同期方式 | 参考: Ariawase の `vbac.wsf`（VBA のエクスポート/インポート）、Rubberduck（C#, GPL-3） | Rubberduck は GPL のため設計の参考のみ |

### 17.5 言語設計・静的解析の参考

| 参考 | 用途 |
|---|---|
| [MS-VBAL]（VBA 言語仕様） | 出力 VBA の意味論（評価順序、型変換、既定メンバー等）の一次資料 |
| Rubberduck のインスペクション一覧 | VBA の罠（§13）とリンタールールの網羅性の確認（設計の参考のみ） |
| twinBASIC | VBA 互換言語の拡張（ジェネリクス等）の設計の参考（商用。参考のみ） |
| TypeScript / C# の言語仕様 | 構文（TS）と数値型・拡張メソッド・ジェネリクスの意味論（C#） |

### 17.6 VS Code 拡張

| 用途 | 採用 | 備考 |
|---|---|---|
| LSP クライアント | `vscode-languageclient` | `ras lsp --stdio` を起動するのみ（§7.4） |
| TextMate 文法 | microsoft/TypeScript-TmLanguage を元に派生 | `byref` / `byval` / `inline` / `noinline` / `resume` と数値リテラルのサフィックスを追加 |
| バンドル・パッケージ | `esbuild`, `@vscode/vsce` | |

---

## 18. 未決事項

現時点でなし。

### 決定済み

* 実装言語は Rust（§7.2）。
* Mac 版 Excel は対象外（§1）。
* オフライン書き込みは初版から対応（§14.9）。
* Range 由来の2次元配列は 0 始まり、ゼロコピーで再基底化（§9.2.1）。
* 数値型は C# 風（`short` / `int` / `long` / `float` / `double`）。`number` は廃止（§2）。
* C# 風の拡張メソッドに対応（§3.2）。
* 長時間ループには、間引き付きで `DoEvents` を自動挿入する（§10.4）。
* Access / Word は当面サポートしない（§1）。
* ジェネリクスは、プロジェクト内で使われる型引数ごとに別の関数・クラスとして出力する（§2.4）。
* データの入れ物は `Type` に変換する構造体を基本とする。オブジェクトリテラル・タプル・分割代入は構造体の構文として提供し、値が構造体の `Map` はコンパイラがクラスに置き換える（§2.5）。
* Excel / VBA / Office のメンバーとグローバルは camelCase で参照し、生成する VBA にはタイプ ライブラリの綴りを出力する。VBA の綴りも受け付けるが警告とし、自動で書き換えられるようにする（§15.3.1）。
* ホストのコレクションの配列メソッドは `For Each` に展開し、結果は配列で返す（§4.4）。
* ユーザーフォームのコードビハインドは RAS で書き（`forms/<Name>.ras`）、フォームのコードモジュールにコンパイルする。イベントは `@on("<コントロール>.<イベント>")` で受け取り、`this` がフォームを表す。`ras form pull` は VBA のコードを RAS に変換する（§14.11.2、§14.11.6）。
* 同期（ライブ同期・`ras pack`）は、ブックの手書きの標準モジュール・シート / `ThisWorkbook` のコード・VBE で作ったフォームを RAS に変換して取り込み、変換しきれたものから RAS の生成コードで置き換える（§14.7.1）。非管理モジュールを `vba/` で双方向に同期する方式（§14.7）より先に、RAS 管理へ移す方式を実装する。
* テストは vitest 形式（`describe` / `test` / `expect`）で、本体とは別の `test/*.test.ras` に書く。アノテーション（`@test`）方式は採らない。`describe` / `test` はトップレベルと `describe` の中に限り、名前は文字列リテラルとして、実行せずに列挙できるようにする。既定の実行先はExcel 互換レイヤーとし、テストごとにブックを `beforeAll` 後の状態に戻す（§14.12）。
* RAS のファイルと VBA のモジュールは一対一に対応させる（§12.1.1）。シート・`ThisWorkbook` のコードは、VBE の「Microsoft Excel Objects」に当たる `objects/` の `<コード名>.ras`・`ThisWorkbook.ras` に書き、ドキュメントモジュール全体をそのファイルから生成する。イベントは `@on("Worksheet.<イベント>")` / `@on("Workbook.<イベント>")` で受け取り、`this` がシート（ブック）を表す。VBA がドキュメントモジュールに置けないものはエラーにする（§12.2）。クラスは従来どおり、1 つのファイルに複数書け、クラスごとにクラスモジュールを生成する。
* シートの上の ActiveX コントロールのイベントは、そのシートのファイルの `@on("<コントロール名>.<イベント>")` で受け取る（§12.2.1）。`WithEvents` に当たる書き方は設けず、`@on("<変数名>.<イベント>")` のハンドラがある変数・フィールドを `WithEvents` として出力する（§12.2.2）。
* RAS が生成したモジュールを VBE で編集した場合、前回書き込んだコードとプロシージャ単位で比べ、足されたものは RAS のファイルに取り込む。生成したコードの書き換え・削除はドリフトとして扱う（§14.7.3）。
* シートの追加・複製・削除・名前の変更は、`objects/` にファイルを作る・消すことでは行わず、ブックとファイルを一緒に変えるコマンド（`ras sheet`、VS Code のコマンド）で行う。見出しの名前や位置を指定でき、ファイル名の打ち間違いでシートができることがないためである（§14.16）。Excel で複製したシートのコードは消さず、同期がコピー元のファイルを複製する（§14.7.2）。
