//! `ras explain <code>`: what a diagnostic means, what usually causes it and how to fix it.
//!
//! Every code the compiler, the checker of user forms and the CLI report has an entry
//! (`every_code_is_explained` checks their sources). A crate of its own, which the CLI and the
//! playground (`ras-wasm`) both use.

mod en;

use en::EN;

/// (code, what it is about, the explanation: cause and fix, an example).
pub struct Entry {
    pub code: &'static str,
    pub title: &'static str,
    pub body: &'static str,
    pub example: &'static str,
}

const fn e(code: &'static str, title: &'static str, body: &'static str) -> Entry {
    Entry {
        code,
        title,
        body,
        example: "",
    }
}

const fn x(
    code: &'static str,
    title: &'static str,
    body: &'static str,
    example: &'static str,
) -> Entry {
    Entry {
        code,
        title,
        body,
        example,
    }
}

pub const ENTRIES: &[Entry] = &[
    // ---- 構文・宣言
    x(
        "E0001",
        "構文エラー",
        "ソースを構文解析できませんでした。メッセージの位置の直前に、閉じていない括弧・波括弧、足りない `;`、RAS に無い構文（`var`、`function*`、`async` など）がないか確かめてください。VBA の構文（`Dim`、`End If`）はそのままでは書けません。",
        "// 誤り\nif (x > 0) {\n    total += x\n// 正しい\nif (x > 0) {\n    total += x;\n}",
    ),
    e("E0101", "名前の重複", "同じスコープ（モジュール、関数、ブロック）に同じ名前の宣言が 2 つあります。`import` した名前とモジュール内の宣言が重なる場合もこのエラーになります。どちらかの名前を変えるか、`import { a as b }` で別名を付けてください。"),
    e("E0102", "VBA モジュール名の重複", "ファイル名から決まる VBA のモジュール名が、ほかのファイルと重なっています（`str_util.ras` と `StrUtil.ras` はどちらも `StrUtil`）。VBA のモジュール名は大文字小文字を区別せず、プロジェクトの中で 1 つでなければなりません。どちらかのファイル名を変えてください。"),
    e("E0103", "`Main` の重複", "トップレベルに書いた文は `Main` という Sub にまとめられます。同じモジュールに `Main` という関数があると重なります。関数の名前を変えるか、トップレベルの文を関数の中に移してください。"),
    e("E0104", "`using` の場所", "`using` は関数の中でだけ使えます（関数を抜けるときに後始末をするため）。モジュールのトップレベルの変数には `let` / `const` を使ってください。"),
    e("E0105", "関数の本体がない", "`declare` の付かない関数には本体（`{ ... }`）が必要です。外部の関数を宣言するなら `declare function` か `declare module \"dll\" { ... }` を使います。"),
    e("E0106", "コンストラクタの重複", "クラスに書けるコンストラクタは 1 つです（オーバーロードはありません）。引数を省略可能にするか、作り方ごとに `static` メソッドを用意してください。"),
    e("E0107", "列挙値の範囲", "列挙型の値は `int`（32bit）に収まる整数でなければなりません。"),
    e("E0108", "ジェネリックな型エイリアス", "`type Pair<T> = ...` のような型引数のある型エイリアスには対応していません。`struct` / `interface` をジェネリックにするか、具体的な型で書いてください。"),
    e("E0109", "`namespace` の場所", "`declare namespace` は型定義ファイル（`types/*.d.ras`）でだけ使えます。ふつうのモジュールでは、ファイルがそのまま名前空間（`src/m.ras` は `M.foo()`、または `import * as m from \"src/m\"`）になります。"),
    e("E0110", "組み込みの型の名前", "`int`・`string` などの基本の型と、`Array`・`Map`・`Error` などの組み込みの型の名前は、クラス・インターフェース・構造体・列挙型・型エイリアスの名前に使えません（書いても組み込みの型のほうが使われます）。別の名前を付けてください。"),
    e("E0120", "`vba:` インポートのモジュールが無い", "`import ... from \"vba:Module1\"` は、RAS が管理していない VBA の標準モジュール `vba/Module1.bas` の公開の `Sub` / `Function`・`Public` の定数と変数・列挙型を取り込みます。そのファイルがありません。`ras unpack` か `ras sync --pull` でブックから取り出すか、モジュールの名前を確かめてください（大文字小文字は区別しません）。クラス・フォーム・シートのモジュールは取り込めません。"),
    x(
        "E0121",
        "モジュールが見つからない",
        "`import` の `from` に書いたモジュールがありません。パスは、どのファイルからでもプロジェクトのフォルダー（`ras.toml` のあるフォルダー）から書き、拡張子 `.ras` は書きません（`\"src/lib/str\"`、テストの補助の `\"test/helper\"`）。RAS標準ライブラリは `\"win32\"` のようにパスなしで書きます。`src/` のモジュールは、`import` しなくても `Str.padLeft(...)` のようにモジュール名で呼べます。",
        "// src/report.ras から src/lib/str.ras を使う\nimport { padLeft } from \"src/lib/str\";",
    ),
    e("E0122", "自分自身のインポート", "モジュールが自分自身を `import` しています。同じファイルの中の宣言は、`import` なしで使えます。"),
    e("E0123", "`export` されていない名前", "`import { a }` の `a` が、相手のモジュールで `export` されていません。相手の宣言に `export` を付けるか、名前の綴りを確かめてください（大文字小文字を区別します）。"),
    e("E0124", "シート・フォームのファイルのインポート", "シート・`ThisWorkbook` のファイル（`objects/`）と、フォームのファイル（`forms/`。テストからは除く）は `import` できません。シートの `export function` は `Sheet1.clearInput()`、ブックは `thisWorkbook.refresh()`、フォームは `frmInput.show()` のように、どこからでも名前で使えます。"),
    e("E0130", "構造体のフィールドの型", "`struct` のフィールドには型注釈（`x: int;`）が必要です。"),
    e("E0131", "`declare` した変数の型", "`declare const` / `declare let` は値を持たないので、型注釈が必要です。"),
    e("E0132", "`null` で初期化するフィールドの型", "`= null` からは型が決まりません。`item: Excel.Range = null;` のように型注釈を付けてください。"),
    e("E0133", "`const` の初期化", "`const` には初期化式が必要です。後から代入するなら `let` を使ってください。"),
    e("E0140", "`super`", "クラスの継承（`extends` で実装を引き継ぐこと）には対応していないため、`super` は使えません。共通の処理は別のクラスや関数にして呼び出す形（委譲）にしてください。インターフェイスの `implements` は使えます。"),
    e("E0141", "`implements` の対象", "`implements` に書けるのはインターフェイスだけです（クラスは書けません）。"),
    x(
        "E0150",
        "ラムダの引数の型",
        "アロー関数の引数の型を、渡す先から決められませんでした。変数に入れるラムダや、`any` を受け取る引数に渡すラムダでは、引数に型注釈を付けてください。",
        "const double = (n: int) => n * 2;",
    ),
    e("E0151", "`this` 引数の位置", "拡張メソッドの `this` は第 1 引数にだけ書けます（`function lastRow(this: Excel.Worksheet, col: int)`）。"),
    e("E0152", "可変長引数の書き方", "可変長引数は `function f(first: string, ...rest: any[])` のように、関数・クラスのメソッド・コンストラクタの最後の引数にだけ書けます。型は `any[]`、`byref`・`?`・既定値は付けられません（渡されなければ空の配列になります）。アロー関数・インターフェイスのメンバー・`declare` の関数には書けないので、配列を 1 つ受け取るようにしてください。"),
    e("E0153", "省略可能な引数の順序", "省略可能な引数（`x?: int`、`x: int = 0`）の後ろに、必須の引数は置けません。必須の引数を前に並べてください。"),
    e("E0154", "`byref` と省略", "`byref` の引数は、呼び出し元の変数を書き換えるためのものなので省略できません。"),
    e("E0155", "アクセサーの形", "`get` / `set`（クラス、モジュール、シート・フォームのファイルのプロパティ）の宣言が規則に合っていません。setter は、代入された値を最後の引数で受け取ります（`set name(value: T)`。省略可能にはできません）。引数のあるプロパティでは、setter の引数は getter の引数の後ろに値を足したもので、数・型・省略できるかどうかを揃えます（`get item(key: string): T` と `set item(key: string, value: T)`）。getter の型と setter の値の型も同じにします（VBA の `Property Get` / `Let` が食い違うとコンパイルできないためです）。型パラメーター・`byref`・`@macro` などのデコレータは付けられず、型定義（`.d.ras`）には書けません。"),
    e("E0160", "`@alias` の場所", "`@alias(\"RealName\")` は、`declare module \"dll\" { ... }` の中の関数（DLL の関数の別名）にだけ付けられます。"),
    x(
        "E0161",
        "`@on` の書き方",
        "`@on` には `\"対象.イベント\"` の形の文字列を渡します。対象は、シートのファイル（`objects/Sheet1.ras`）では `Worksheet`、`objects/ThisWorkbook.ras` では `Workbook`、フォームのコードビハインドではコントロール名か `UserForm` です。",
        "// objects/Sheet1.ras\n@on(\"Worksheet.Change\")\nfunction changed(target: Excel.Range) {\n}",
    ),
    e("E0162", "ジェネリック関数の入口", "型引数のある関数は、マクロの入口・`@on`・`@init` にできません（Excel が呼ぶときに型が決まらないため）。具体的な型で呼び出す関数で包んでください。"),
    e("E0163", "リボンのコールバックの書き方", "`@ribbon` の関数は Excel がリボンの XML に書かれた名前で呼びます。`@macro`・`@on`・`@init`・`@udf` と一緒には付けられず、ジェネリック関数にもできません。引数に `byref`・`...`・`this` は使えません。`getLabel` のように値を渡すコールバックは、`byref` の引数ではなく戻り値で返します（RAS が `ByRef returnedVal` の `Sub` を生成します）。"),
    e("E0170", "型が見つからない", "型注釈に書いた名前の型がありません。綴り（大文字小文字を区別します）、`import` の有無、ホストの型の名前空間（`Excel.Range`、`Scripting.Dictionary`）を確かめてください。型ではない名前（関数・変数）を型として書いた場合もこのエラーになります。"),
    e("E0171", "既定の型引数の順序", "既定の型引数（`T = int`）を持つ型パラメータの後ろの型パラメータにも、既定の型引数が必要です。"),
    // ---- 名前
    x(
        "E0201",
        "名前が見つからない",
        "その名前の変数・関数・型がスコープにありません。よくある原因: 綴りの違い（大文字小文字を区別します）、`import` していない、VBA の名前をそのまま書いた（`MsgBox` ではなく `msgBox`。`ras check --fix` で直せます）、シートのコード名がブックに無い（`ras.toml` の `workbook` のブックから読みます。`ras book dump` で確かめられます）。",
        "import { lastRow } from \"src/util\";\n\nexport function run() {\n    msgBox(Sheet1.lastRow());\n}",
    ),
    e("E0202", "フィールドがない", "構造体・オブジェクト型に、その名前のフィールドがありません。オブジェクトリテラルに余分なフィールドを書いた場合もこのエラーになります。宣言のフィールド名と綴りを合わせてください。"),
    // ---- 型
    x(
        "E0301",
        "代入できない型",
        "値の型が、代入先（変数・引数・戻り値）の型に合いません。暗黙に行う変換は、情報が失われないもの（`int` → `long` → `double` など）だけです。小さい型への変換・文字列と数値の変換は `as` で明示します。`any`（セルの値など）は型付きの変数にそのまま代入できます（実行時に変換します）。構造体は `any` に入れられません。",
        "const n: int = ws.cells(1, 1).value;      // any → int は実行時に変換\nconst s: string = n as string;           // 数値 → 文字列は as\nconst i: int = 2.7 as int;               // 2（ゼロ方向に切り捨て）",
    ),
    e("E0302", "型が一致しない", "2 つの式（条件演算子の両辺、配列リテラルの要素など）の型が合わず、どちらかに寄せることもできません。片方を `as` で変換するか、両方を受けられるユニオン型（`string | int`）の型注釈を付けてください。"),
    x(
        "E0303",
        "条件式の型",
        "`if` / `while` / 条件演算子の条件は `boolean` でなければなりません。数値・文字列・オブジェクトをそのまま条件にはできないので、比較を書いてください。",
        "if (count != 0) { }          // if (count) は書けない\nif (name != \"\") { }\nif (range != null) { }",
    ),
    e("E0304", "列挙できない値の `for...of`", "`for...of` で列挙できるのは、配列（2 次元配列は 1 行ずつの写し）・範囲（`0..n`）・`Collection` などのホストのコレクション・`map.keys()` / `map.values()` です。`Map` そのものは列挙できません（`map.keys()` を列挙してください）。"),
    e("E0305", "`case` の値の型", "`case` の値を `switch` の値と比較できません（型が違います）。同じ型の値を書いてください。"),
    e("E0306", "`default` の重複", "`switch` に `default` は 1 つだけ書けます。"),
    e("E0307", "`void` の関数からの戻り値", "戻り値の型が `void` の関数で `return 値;` と書いています。戻り値の型注釈を付けるか、値を返さないようにしてください。"),
    e("E0308", "`null` を返す関数の型", "`return null;` だけからは戻り値の型が決まりません。`function find(): Excel.Range` のように戻り値の型注釈を付けてください。"),
    e("E0309", "ラムダの中からの `break`", "アロー関数の中から、外側のループを `break` / `continue` できません。`forEach` の代わりに `for...of` を使ってください。"),
    x(
        "E0320",
        "ラムダが捕捉する変数",
        "アロー関数から参照できる外側のローカル変数は、再代入されないものだけです（VBA にクロージャが無く、値を写して渡すため）。変数を `const` にするか、ループなら `for...of` に書き換えてください。テストファイル（`test/`）では、この制限はありません。",
        "// 誤り: total は再代入されている\nlet total = 0;\nitems.forEach(x => { total += x; });\n// 正しい\nlet total = 0;\nfor (const x of items) {\n    total += x;\n}\n// または\nconst total = items.reduce((sum, x) => sum + x, 0);",
    ),
    e("E0321", "2 次元配列の行への書き込み", "2 次元配列の `a[行]` は、その行の写し（`T[]`）です（VBA の 2 次元配列に行という単位が無いため、要素を 1 つずつ写す）。写しに代入したり（`a[行] = 行`）、`push` などのメソッドで書き換えたりしても、元の配列は変わりません。`a[行][列]` に要素ごとに代入してください。行を足すには `a.push(行)` を使います。"),
    e("E0322", "ラムダの中からの書き換え", "アロー関数の中から、外側の変数・配列・モジュール変数を書き換えることはできません（E0320 と同じ理由）。`for...of` のループにするか、`reduce` / `map` で値を返す形にしてください。テストファイルでは、この制限はありません。"),
    e("E0323", "`const` への再代入", "`const`（および `using`・`catch (e)` の変数、宣言されたホストの値）には再代入できません。書き換えるなら `let` で宣言してください。読み取り専用のフィールド、setter（`set name(value: T)`）のないプロパティへの代入もこのエラーです。"),
    e("E0324", "配列の引数への再代入", "配列は参照渡しのため、引数の配列に代入すると呼び出し元の配列も置き換わります。意図しているなら `byref` を付けて明示し、そうでなければローカル変数に写してから書き換えてください。"),
    e("E0325", "代入できない場所", "代入の左辺が、変数・フィールド・配列の要素・プロパティではありません（関数の呼び出しの結果、リテラル、文字列の 1 文字など）。呼び出しの形の左辺（`obj.name(i) = v`）に代入できるのは、引数のあるプロパティだけです: `get` / `set` で宣言したもの、`object` / `any` のメンバー（実行時に探します）、型定義で `@property` と記されたホストのメンバー（`listBox.selected(i)`、`ws.cells(r, c)` など）。セル範囲を返すプロパティへの代入（`ws.cells(1, 2) = v`）はその `value` への代入なので、オブジェクトは代入できません。"),
    e("E0326", "書き込み専用のプロパティの読み取り", "setter（`set name(value: T)`）だけがあって getter のないプロパティは、値を読み取れません。`+=` や `++` も、いまの値を読むので使えません。読み取るなら `get name(): T` を宣言してください。"),
    e("E0330", "再帰する関数の戻り値の型", "自分自身を（直接または間接に）呼ぶ関数は、戻り値の型を推論できません。戻り値の型注釈を付けてください。"),
    e("E0331", "型を推論できない変数", "モジュール変数を、その初期化より前に参照しています。型注釈を付けるか、宣言の順序を入れ替えてください。"),
    e("E0340", "インターフェイスの未実装", "`implements` したインターフェイスのメソッド・プロパティが、クラスにありません。すべて実装してください。"),
    e("E0341", "インターフェイスとの不一致", "クラスのメソッドの引数・戻り値の型が、インターフェイスの宣言と合いません。"),
    e("E0342", "VBA で実装できないインターフェイスのメンバー", "VBA の `Implements` は、名前に `_` を含むメンバーを実装できません（クラスのプロシージャ `<インターフェイス>_<メンバー>` を、VBA が誤った `_` で分けるため。実際の Excel では「オブジェクト モジュールにはインターフェイス … 用の … が必要です」というコンパイル エラーになります）。VBA の予約語と同じ名前のメンバー（`print` など。VBA では `print_` になる）も同じです。インターフェイスのメンバーの名前を、`_` を含まない、予約語でない名前に変えてください（例: `area_px` → `areaPx`）。インターフェイスの名前の `_` は問題ありません。"),
    x(
        "E0350",
        "`resume;` の使い方",
        "`catch { resume; }`（エラーを無視して次の文へ進む。VBA の `On Error Resume Next`）のブロックには、`resume;` だけを書きます。エラーのときに処理をするなら、`resume;` を使わずに `catch (e) { ... }` と書いてください。",
        "try {\n    ws.showAllData();      // フィルターが無いとエラーになるが、無視する\n} catch {\n    resume;\n}",
    ),
    e("E0351", "`throw` できる値", "`throw` できるのは、`new Error(\"説明\")`、`catch (e)` で受け取ったエラー（再送出）、文字列のいずれかです。数値やオブジェクトは投げられません。"),
    e("E0352", "関数の中の関数", "関数の中に `function` は宣言できません。アロー関数を `const` に入れるか、モジュールのトップレベルに出してください。"),
    e("E0360", "`void` 型の変数", "`void`（戻り値なし）の式を変数に入れようとしています。値を返さない関数の呼び出しを、代入の右辺に書いていないか確かめてください。"),
    e("E0361", "`using` の対象", "`using` に書けるのは、`dispose()` を持つオブジェクトか、`fastMode()` / `suspendCalc()` などアプリケーション状態を返す関数の結果です。"),
    e("E0370", "値を返さない式", "`void` の式（値を返さない関数の呼び出しなど）を、値が要る場所に書いています。"),
    e("E0380", "整数リテラルの範囲", "整数リテラルが `long`（64bit）の範囲を超えています。実数にするなら小数点を付けてください（`1e20`、`12345678901234567890.0`）。"),
    e("E0381", "テンプレート文字列に埋め込めない値", "`${...}` に書けるのは、文字列にできる値（数値・文字列・真偽値・日付・`any`）です。配列・構造体・オブジェクトは、要素やプロパティを取り出して埋め込んでください。"),
    e("E0382", "関数を値として使う", "宣言した関数の名前を、そのまま値として渡すことはできません。呼び出す（`f()`）か、アロー関数で包んでください（`x => f(x)`）。"),
    e("E0383", "`this` の場所", "`this` は、クラスのインスタンスメソッド、拡張メソッド（`this` 引数のある関数）、フォームのコードビハインドでだけ使えます。"),
    e("E0384", "2 次元配列のリテラル", "`[[1, 2], [3, 4]]` を 2 次元配列の変数に入れることはできません。`new Array<int>(行数, 列数)` で作って要素を入れるか、`Range.value` に渡すだけならそのまま渡してください。"),
    e("E0385", "空の配列リテラルの型", "`[]` からは要素の型が決まりません。`let a: int[] = [];` のように型注釈を付けてください。"),
    e("E0386", "範囲（`..`）と末尾からの位置（`^`）", "範囲 `xs[a..b]`（`a` から `b` の手前まで）と末尾からの位置 `xs[^n]` は、配列と文字列の添字にだけ書けます（Map・タプル・2 次元配列の行の切り出しは不可）。範囲は `for (const i of 0..n)` の列挙にも使えますが、そこでは終わりが必要で、`^` は使えません。範囲には代入できず、変数に入れることもできません。`step(n)` の間隔は 1 以上です（逆順は `toReversed()`）。"),
    e("E0387", "数値が必要", "算術演算子（`-` `*` `/` など）の両辺は数値でなければなりません。文字列やセルの値を計算に使うときは、`as double` / `as int` で変換してください。"),
    e("E0388", "オプショナルチェーン", "`a?.b` には対応していません。`if (a != null) { ... a.b ... }` と書いてください。"),
    e("E0389", "配列の添字の型", "配列の添字は整数でなければなりません。実数や `any` は `as int` で変換してください。"),
    e("E0390", "変換できない型", "`as` で、その型からその型へは変換できません（オブジェクトと数値、構造体と文字列など）。"),
    e("E0391", "`instanceof` の左辺", "`instanceof` の左辺は、オブジェクト（クラス・ホストの型・`object`・`any`・ユニオン型）でなければなりません。数値や文字列の種類は `typeof` で調べます。"),
    e("E0392", "タプルの要素の数", "タプル（`[int, string]`）に入れる配列リテラルや分割代入の要素の数が、型と合いません。"),
    e("E0393", "拡張メソッドの候補が複数", "同じ名前の拡張メソッドが複数のモジュールから見えていて、どれを呼ぶか決められません。使う方だけを `import` するか、関数として呼んでください（`lastRow(ws)`）。"),
    e("E0394", "構造体のフィールドの公開", "クラスの、構造体型（`struct`・タプル・構造体の配列）のフィールドは `private` にしてください（VBA のクラスは、ユーザー定義型を公開メンバーにできません）。外から使うなら、要素を返すメソッドを用意します。"),
    e("E0395", "型の混在した演算", "`decimal` / `currency` と実数のように、暗黙に寄せると精度が変わる型どうしの演算です。どちらかを `as` で変換して、結果の型を明示してください。"),
    e("E0396", "比較できない型", "その 2 つの型は `==` / `<` などで比較できません（文字列と数値、オブジェクトと数値など）。片方を `as` で変換してください。オブジェクトどうしの `==` は同一性（VBA の `Is`）です。`Range` やイベントの引数の `MSForms.ReturnInteger` などは、`.value` で値を取り出して比べます（`keyCode.value == vbKeyEscape`）。"),
    e("E0397", "定数式のゼロ除算", "定数だけの式で、0 で割っています。"),
    e("E0398", "フィールドの初期化式のラムダ", "クラスのフィールドの初期化式には、アロー関数を書けません。コンストラクタの中で代入してください。"),
    e("E0399", "ラムダの `byref` 引数", "アロー関数の引数に `byref` は付けられません。通常の関数にしてください。"),
    e("E0400", "ラムダの引数の数", "アロー関数の引数が、渡す先の関数型より多すぎます。"),
    e("E0401", "型引数の指定", "`f<int>(...)` のような型引数は、ジェネリックな関数・クラスの呼び出しにだけ書けます。"),
    e("E0402", "引数の数", "呼び出しの引数の数が、宣言と合いません。省略できるのは、`?` か既定値のある引数だけです。ユニオン型の値のメンバーを呼ぶときは、すべての型で呼び出せる引数でなければなりません。"),
    e("E0403", "`new` のない呼び出し", "クラスのインスタンスは `new Name(...)` で作ります（`Name(...)` とは書けません）。"),
    e("E0404", "型引数の制約", "型引数が、型パラメータの制約（`T extends Comparable` など）を満たしていません。"),
    e("E0405", "型引数を推論できない", "ジェネリック関数の型引数を、引数の型から決められませんでした。`f<int>(...)` のように型引数を明示してください。"),
    x(
        "E0406",
        "`byref` 引数に渡す値",
        "`byref` の引数には、変数を渡さなければなりません（呼び出された側が書き換えるため）。リテラルや式を渡すときは、いったん変数に入れてください。`byref` の `any` の引数（VBA の `ByRef … As Variant`）には、式も渡せます（一時的な値が渡り、書き換えは捨てられます）。",
        "let count = 0;\ntally(count);            // function tally(byref n: int)",
    ),
    e("E0407", "`byref` 引数の型", "`byref` の引数に渡す変数の型は、引数の型と同じでなければなりません（変換すると参照渡しにならないため）。同じ型の変数を用意してください。"),
    e("E0408", "`Map` のキーの型", "`Map<K, V>` のキーに使えるのは、数値・文字列・日付です。"),
    e("E0409", "インターフェイスの `new`", "インターフェイスのインスタンスは作れません。それを `implements` したクラスを `new` してください。"),
    e("E0410", "`fastMode` のオプション", "`fastMode({ ... })` に書けるオプションは `screen` / `events` / `calc` / `alerts` です。"),
    e("E0411", "名前付き引数を使えない呼び出し", "名前付き引数（`f(a: 1, c: 2)`）は、宣言の分かっている関数・メソッド・コンストラクタの呼び出しでだけ使えます。ラムダ（関数型の値）や組み込みメソッドの呼び出しでは、位置で渡してください。遅延バインディング（`any` / `object` のメンバー）の呼び出しには書けます（VBA が実行時に名前で探します）。"),
    e("E0412", "可変長引数への名前付き引数", "可変長引数（`...args`）には、名前を付けて渡せません。位置で渡してください。"),
    e("E0413", "名前付き引数の後の位置引数", "名前付き引数の後ろに、名前のない引数は書けません。位置で渡す引数を先に書いてください。"),
    e("E0414", "必須の引数の不足", "名前付き引数で呼び出したとき、必須の引数が指定されていません。"),
    e("E0415", "絞り込まれた変数の参照渡し", "`instanceof` / `typeof` で型が絞り込まれている変数は、`byref` の引数に渡せません（書き換えられると絞り込みが崩れるため）。別の変数に入れてから渡してください。"),
    e("E0416", "`fileOpen` の定数の引数", "`fileOpen` のモード・アクセス・ロック（3〜5 番目の引数）は、VBA の `Open` 文のキーワード（`For Output`、`Access Read`、`Shared` など）になるため、定数（`forOutput`、`accessRead`、`lockShared` など）を直接書きます。変数や式で選ぶときは、`if` / `switch` で `fileOpen` の呼び出しを分けてください。"),
    e("E0417", "複数の添字を使えない値", "複数の添字（`v[i, j]`）は、`any`（`cellValue`・`object`）の値にだけ書けます。VBA の多次元配列（`redim(a, 1, n, 1, 3)` で作った配列や、複数セルの `range.value`）の要素を `v(i, j)` として参照するためのものです。型の付いた 2 次元配列（`T[][]`）の要素は `a[r][c]` と書きます。タプル・`Map`・文字列には使えません。"),
    e("E0418", "`redim` / `redimPreserve` / `erase` の引数", "`redim(a, 下限, 上限, …)`・`redimPreserve(a, 下限, 上限, …)`・`erase(a)` の 1 番目の引数は、`any` の変数（ローカル変数・引数・モジュール変数・クラスのフィールド `this.f`）です。添字の範囲は、次元ごとに下限と上限を 2 つずつ書きます（`redim(a, 1, rows, 0, cols - 1)` は `ReDim a(1 To rows, 0 To cols - 1)`。60 次元まで）。型の付いた配列（`T[]`）は RAS が大きさを管理するので、`push` で伸ばすか `new Array<T>(n)` で作り直し、`clear()` で空にします。"),
    e("E0420", "`inline` 関数の再帰", "`inline` を付けた関数が（直接または間接に）自分を呼んでいるため、展開できません。`inline` を外してください。"),
    e("E0430", "大文字小文字だけが違う名前", "VBA は名前の大文字小文字を区別しないため、`count` と `Count` のような名前は同じものになります。どちらかの名前を変えてください。"),
    // ---- コード生成
    e("E0601", "クラスのジェネリックメソッド", "クラスのメソッドに型引数を付けることには、まだ対応していません。モジュールの関数（拡張メソッド）にしてください。"),
    e("E0602", "終わらないジェネリックの展開", "ジェネリック関数が、呼び出すたびに新しい型で自分を呼んでいるため、展開が終わりません。再帰の中で型引数が変わらないようにしてください。"),
    e("E0603", "3 次元以上の配列", "配列は 2 次元（`T[][]`）までです。それ以上は、構造体の配列や `Map` で表してください。"),
    e("E0610", "`@on` を書く場所・シートのファイル", "イベントハンドラ（`@on`）は、そのイベントを起こすシート・ブックのファイルに書きます。シートのイベントは `objects/<シートのコード名>.ras` に `@on(\"Worksheet.Change\")`、ブックのイベントは `objects/ThisWorkbook.ras` に `@on(\"Workbook.Open\")` と書きます（`src/` のファイルは標準モジュールで、イベントを受け取れません。以前の `@on(\"Sheet1.Change\")` の書き方は使えません）。`objects/` のファイルの名前は、ブックにあるワークシートのコード名にします。コード名は、シートの見出しの名前ではなく、VBE のプロジェクトに表示される名前（`Sheet1` など）です。`ras book dump` で確かめられます。シートのコード名を変えたときは、ファイル名も変えてください。"),
    e("E0611", "`@on` / `on` のイベント", "その対象に、そのイベントはありません（または対応していません）。ブックは `Workbook.Open`・`Workbook.SheetChange` など、シートは `Worksheet.Change`・`Worksheet.SelectionChange` などです。シートの上のコントロールでは、フォームが起こす `Enter` / `Exit` / `BeforeUpdate` / `AfterUpdate` は使えず、代わりに `GotFocus` / `LostFocus` を使います。"),
    e("E0612", "イベントの引数の数", "`@on` のハンドラ（`on` に渡したハンドラ）が受け取る引数の数が、イベントの引数より多すぎます。イベントの引数を前から順に受け取ります（後ろは省けます）。"),
    e("E0613", "コントロールが見つからない", "`@on(\"btnOK.Click\")` のコントロールが、フォームのデザイン（`forms/<名前>.form.json`）やシートにありません。フォーム自身のイベントは `UserForm.Initialize`、シート自身は `Worksheet.Change`、ブックは `Workbook.Open` のように書きます。シートの上のコントロールは、ブックのファイルから読みます（Excel で足したコントロールは、ブックを保存すると使えます）。"),
    e("E0614", "イベント プロシージャと同じ名前", "関数の名前が、VBA のイベント プロシージャの名前（`Worksheet_Change`、`btnOK_Click` など）と同じです。生成するプロシージャと重なるので、関数の名前を変えてください（イベントは `@on` で受け取ります）。"),
    e("E0619", "クラスのイベントの宣言", "クラスの `event Changed(index: int);` は、そのクラスのオブジェクトが起こすイベントです（VBA の `Event`）。本体は書かず、`this.Changed(1)` のように呼ぶとイベントが起きます（VBA の `RaiseEvent`）。受け取る側は、そのクラスの型の変数・フィールドに `@on(\"<変数名>.Changed\")` を書きます。`static`・ジェネリック・戻り値・省略可能な引数・可変長引数・`private` は書けません。"),
    e("E0615", "イベントを受け取れない変数", "`@on(\"<変数名>.<イベント>\")` は、変数に入れたオブジェクトのイベントを受け取ります（VBA の `WithEvents`）。変数の型は、イベントを持つクラスの型を 1 つだけ書きます（`Excel.Application`・`Excel.Workbook`・`Excel.Worksheet`・`Excel.Chart`・`MSForms.CommandButton` など）。`object`・`any`・ユニオン型・配列・`event` を宣言していないクラスは使えません。`const` と `export` も付けられません。書ける場所は、シート・`ThisWorkbook` のファイルとフォームのコードビハインドのトップレベルの変数、クラスのフィールドです。"),
    x(
        "E0616",
        "`on` でイベントハンドラを付けられない",
        "`on` / `addEventListener` は、イベントを持つオブジェクト（`MSForms.CommandButton` などのコントロール、`Excel.Application`・`Excel.Workbook`・`Excel.Worksheet`・`Excel.Chart`・`Excel.QueryTable`）と、`onAction` を持つオブジェクト（`Excel.Shape`）で使えます。これらの配列・コレクション（`this.controls`、`book.worksheets`）と `MSForms.Control` にも使えます。フォーム自身のイベントは `@on(\"UserForm.<イベント>\")` で受け取ります。イベントの名前は文字列リテラルで書きます（実行時に決まる名前は使えません）。",
        "this.controls.on(\"Change\", (c) => { c.tag = \"edited\"; });\nthis.btnOK.on(\"Click\", () => { this.hide(); });",
    ),
    x(
        "E0617",
        "`on` に渡せない関数",
        "図形などの `onAction` を持つオブジェクトの `on(\"Click\", …)` には、Excel がマクロとして呼べる関数の名前を渡します（`src/` か `objects/` のファイルの、引数も戻り値もない `export function`、または `@macro` を付けた関数）。Excel はマクロの名前をブックに保存するので、アロー関数・変数に入れた関数・フォームの関数は登録できません。コントロールやシートの `on` に関数の名前を渡すときは、`byref` の引数を持たない関数にします（イベントを取り消すには、ハンドラから `false` を返します）。",
        "export function reload() {\n    Sheet1.calculate();\n}\n\nexport function setup() {\n    Sheet1.shapes(\"btnReload\").on(\"Click\", reload);\n}",
    ),
    e("E0620", "`default` の位置", "`switch` の `default` は、最後に書いてください。"),
    e("E0630", "フォームのコードビハインドに書けないもの", "`forms/<名前>.ras` はフォームのコードモジュールになるため、トップレベルの文・クラス・インターフェイス・構造体・`export const` などは書けません（関数・変数・`import` を書きます。`export let` はフォームの公開の変数になります）。共通の型やクラスは `src/` のモジュールに置いて `import` してください。"),
    e("E0631", "フォームのデザインがない", "`forms/<名前>.ras` に対応するデザイン `forms/<名前>.form.json` がありません。`ras form new <名前>` で作るか、ブックにあるフォームを `ras form pull` で取り出してください。"),
    e("E0632", "フォームの関数に付けられないデコレータ", "フォームのコードビハインドの関数には、`@macro` / `@init` / `@udf` などを付けられません（標準モジュールの関数に付けるものです）。`src/` のモジュールに書いてください。"),
    x(
        "E0633",
        "フォームの `constructor` の書き方",
        "フォームのコードビハインドの `function constructor(...)` は、`new フォーム名(...)` で作ったインスタンスで、`Initialize` の後に呼ばれます。`export` せず、型パラメーターと戻り値の型を付けずに書きます。",
        "// forms/frmInput.ras\nfunction constructor(name: string, limit: int = 10) {\n    this.txtName.text = name;\n}\n\n// src/main.ras\nconst name = new frmInput(\"山田\").showModal();",
    ),
    e("E0634", "同じフォームの中の `showModal()`", "`showModal()` の戻り値の型は、コードビハインドの `this.close(値)` に渡す値から決まります。そのコードビハインドの関数を調べている途中で同じフォームの `showModal()` を使うと、型が決まりません。`src/` のモジュールの関数から呼んでください。"),
    x(
        "E0635",
        "`close` を呼べる場所",
        "`close(値)` は、フォームのコードビハインドの中で `this.close(値)` と書いて、そのフォームを閉じます。`showModal()` で表示したフォームなら、`showModal()` がその値を返します。ほかのモジュールからは呼べません（`unload(frmInput)` / `frmInput.hide()` を使います）。",
        "@on(\"btnOK.Click\")\nfunction ok() {\n    this.close(this.txtName.text);\n}",
    ),
    e("E0636", "`close` に渡せない値", "`this.close(値)` の値は `showModal()` の戻り値になります。VBA のフォームのメンバーは構造体（`Type`）を受け渡せないため、構造体は渡せません。クラスのインスタンス、ユニオン型、配列などにしてください。"),
    e("E0650", "シート・`ThisWorkbook` のファイルに書けないもの", "`objects/<コード名>.ras`・`objects/ThisWorkbook.ras` は、そのシート・ブックのモジュール（ドキュメントモジュール）になります。VBA がドキュメントモジュールに置けないものと、標準モジュールに置かなければ働かないものは書けません: `export` した変数・定数・列挙型・型エイリアス、構造体・クラス・インターフェイス、`declare module`、トップレベルの文、`@udf` / `@ribbon` / `@init`、拡張メソッド。関数・変数・定数・列挙型は書けます。ほかのモジュールと共有するものは `src/` のモジュールに置いて、`import` して使ってください。"),
    e("E0651", "シート（ブック）のメンバーと同じ名前", "シート・`ThisWorkbook` のファイルの関数・変数の名前が、シート（ブック）が持つメンバー（`name`・`range`・`activate` など）や、シートの上のコントロールと同じです。`Sheet1.name` や `this.name` がどちらを指すか決まらなくなるので、別の名前にしてください。"),
    e("E0640", "ラムダの中の `try` / `using`", "変数に入れる・引数として渡すアロー関数の中では、`try` / `using` を使えません。その処理を通常の関数に切り出して、ラムダから呼んでください。"),
    e("E0642", "アロー関数から参照できないフォーム・シートの変数", "フォームのコードビハインド・シートのファイルのアロー関数（変数に入れる・引数として渡す・`on` のハンドラにするもの）は、VBA では別のクラスになります。VBA はフォーム・シートのモジュールの配列・構造体の変数を公開できないので、アロー関数の中からは参照できません。アロー関数の外で必要な値を `const` に取り出すか、その変数を読み書きする関数を書いて、アロー関数から呼んでください。"),
    e("E0644", "VBA で書けないモジュール名の修飾", "ほかのモジュールの関数・変数は、VBA では `モジュール名.名前` と書きます。VBA は名前の大文字と小文字を区別しないので、呼び出す場所（クラス・モジュール・関数）に、そのモジュールと同じ名前のメンバー・変数・引数があると（`text.ras` を、フィールド `text` のあるクラスから呼ぶなど）、`Text.名前` はそのメンバーを指してしまいます。シート・`ThisWorkbook`・フォームのモジュールでは、そのオブジェクトのメンバーとコントロールも同じです（`shapes.ras` をシートのモジュールから呼ぶと、`Shapes` はシートの `Shapes`）。RAS はそのとき修飾を付けずに書きますが、呼ぶ名前も隠れているか、ほかのモジュールに同じ名前があって決まらないときはこのエラーになります。ファイル（モジュール）の名前か、メンバー・変数の名前を変えてください。"),
    e("E0643", "`export` できないフォームの変数", "フォームのコードビハインドの `export let` は、フォームのモジュールの `Public` 変数になります。VBA はフォームのモジュールの配列（`any[]` 以外）・構造体を公開できないので、その型の変数は `export` できません。値を読み書きする関数を `export` してください。"),
    // ---- テスト
    e("E0701", "テストのファイルのインポート", "`src/` / `forms/` のモジュールから、テスト側のファイル（`test/`、`[test] include` に一致するファイル）は `import` できません（テストはブックに入らないため）。共通の関数は `src/` に置いて、テストから `import` してください。"),
    x(
        "E0702",
        "テストファイルに書けない文",
        "テストファイルのトップレベルと `describe` の本体には、`const` / `let` の宣言と、`describe` / `test` / フックの呼び出しだけを書けます（実行せずにテストを列挙するため）。セルの書き込みなどの準備は、`beforeAll` / `beforeEach` かテストの本体に書いてください。",
        "describe(\"report\", () => {\n    beforeEach(() => {\n        Sheet1.cells(1, 1).value = 1;     // 準備はフックの中に書く\n    });\n    test(\"...\", () => { });\n});",
    ),
    e("E0703", "テストの名前", "`describe` / `test` の名前は、文字列リテラルで書いてください（変数・テンプレート文字列は使えません）。値ごとにテストを作るには `test.each([...])(\"%i の場合\", ...)` を使います。"),
    e("E0704", "テストファイルのデコレータ", "テストファイルの関数には、`@macro` / `@init` / `@udf` / `@on` / `@ribbon` を付けられません（テストはブックに入りません）。"),
    // ---- 出力
    e("E0901", "VBA で使えない文字の識別子", "識別子に、対象のコードページ（`ras.toml` の `[target] codepage`、既定は 932）で表せない文字が含まれています。VBA のソースはそのコードページで保存されるため、識別子の名前を変えてください。"),
    e("E0902", "長すぎる行", "生成した VBA の 1 行が長すぎ、行継続（24 回まで）でも分割できません。式を変数に分けて短くしてください。"),
    e("E0903", "大きすぎるプロシージャ", "VBA は 1 つのプロシージャをコンパイルした結果を 64KB までにする必要があり、超えると Excel でのコンパイルが「プロシージャが大きすぎます」で止まります。生成した VBA のプロシージャ（インデントとコメントだけの行を除く）が 60,000 バイトを超えるとこのエラーにします。メッセージは、そのプロシージャになった RAS の関数を指し、インライン展開が大きさの多くを占めるときは、どの関数の展開が何回でどれだけかを示します。関数を分割するか、展開される関数に `noinline` を付けてください。30,000 バイトを超えたところから、警告 `W0903` で知らせます。"),
    e("E0904", "生成した VBA の問題（RAS の不具合）", "`ras build` は、生成した VBA を 32bit と 64bit の Office の両方の条件（`#If Win64`）で検査し、VBE がコンパイルできないもの（閉じていないブロック、二重の宣言、`PtrSafe` のない `Declare`、閉じていない文字列・括弧、1023 文字を超える行、24 個を超える行継続）を見つけるとこのエラーにします。プログラムの誤りではなく RAS の不具合なので、メッセージとプログラムを報告してください。回避するには、エラーになったモジュールの該当する関数の書き方を変えてみてください。"),
    // ---- 警告
    e("W0903", "VBA の上限に近いプロシージャ", "生成した VBA のプロシージャ（インデントとコメントだけの行を除く）が 30,000 バイトを超えています。VBA の上限はコンパイルした結果の 64KB で、その大きさは Excel でコンパイルするまで分かりません。64bit の Office は 32bit よりコンパイルした結果が大きくなるため、RAS の見積もりより先に上限に達することがあります。インライン展開（`inline` の関数と、ループの中の自動の展開）が大きさの多くを占めるときは、どの関数の展開が何回でどれだけかを示します。展開しない関数に `noinline` を付けるか、関数を分割してください。展開（`inline` の関数も）は、1 つのプロシージャで展開した分が 24,000 バイトを超えると止まります（展開しなかった呼び出しは、関数の呼び出しになります）。"),
    e("W0110", "不明なループのデコレータ", "ループに付けたデコレータ（`@bulk`、`@nodoevents` など以外）は無視されます。綴りを確かめてください。"),
    x(
        "W0121",
        "相対パスの `import`",
        "`import` のパスは、プロジェクトのフォルダーから書きます（`\"src/util\"`）。そのファイルからの相対パス（`./util`、`../src/report`）は廃止しました。今は読み替えて動きますが、`ras check --fix` でプロジェクトのフォルダーからのパスに書き換えられます。",
        "import { padLeft } from \"./lib/str\";     // 警告\nimport { padLeft } from \"src/lib/str\";   // OK",
    ),
    x(
        "W0122",
        "何も取り込まない `import`",
        "`import \"validation\";`（`import {} from \"validation\"`）は、名前を何も取り込まないので何もしません（RAS のモジュールには、`import` したときに動くコードがありません）。RAS標準ライブラリは、名前空間として取り込むか（`import * as z from \"validation\"`）、使う名前を書いて取り込みます（`import { FormValidator } from \"validation\"`）。`src/` のモジュールは `import` しなくても `Main.hoge()` のようにモジュール名で呼べるので、この行は消してかまいません。",
        "import \"validation\";                 // 警告\nimport * as z from \"validation\";       // OK: z.string()",
    ),
    x(
        "W0301",
        "型定義にないメンバー",
        "同梱の型定義に、そのメンバーがありません。VBA には遅延バインディングの呼び出しとして出力されるので、Excel に実際にあるメンバーなら動きますが、綴りが違っていても実行するまで分かりません。メンバーの名前は camelCase で書きます（`ws.usedRange`）。",
        "const ws = Sheet1;\nws.usedRange.clearContents();     // ws.UsedRange ではなく camelCase",
    ),
    e("W0302", "拡張メソッドが使われない", "レシーバの型が `any` / `object` のため、拡張メソッドではなく、オブジェクト自身のメンバーの呼び出し（遅延バインディング）になります。拡張メソッドを呼ぶには、変数に型を付けるか（`const ws: Excel.Worksheet = ...`）、関数として呼んでください。"),
    e("W0303", "標準の拡張メソッドとの重複", "自分で宣言した拡張メソッドが、標準ライブラリの同じ名前のメソッドより優先されます。意図していなければ、名前を変えてください。"),
    x(
        "W0304",
        "VBA の綴りの名前",
        "Excel / VBA のメンバーとグローバルは、RAS では camelCase で書きます（`Cells` → `cells`、`MsgBox` → `msgBox`）。VBA の綴りのままでも動きますが、`ras check --fix` で一括して書き換えられます。",
        "ws.cells(1, 1).value = 1;       // ws.Cells(1, 1).Value ではなく",
    ),
    e("W0305", "ユニオン型の一部にしかないメンバー", "ユニオン型（`Excel.Worksheet | Excel.Chart` など）の値の、一部の型にしかないメンバーを使っています。値がほかの型のときは実行時エラーになります。`instanceof` で型を絞り込んでから使ってください（`if (sh instanceof Excel.Worksheet) { ... }`）。"),
    e("W0306", "ユニオン型の値の変換", "ユニオン型の値を、その一部の型として扱っています。値がほかの型のときは、実行時エラーになるか変換されます。`instanceof` / `typeof` で絞り込むか、`as` で変換を明示してください。"),
    x(
        "W0307",
        "`any` の値に文字列のメソッド",
        "`trim` / `includes` / `split` などの文字列のメソッドは、値の型が `string` のときだけ使えます。`any` / `cellValue` の値（`strConv` などの VBA の関数の戻り値、`object` のメンバー、セルの値）に書くと、VBA では値のメンバーの呼び出し（遅延バインディング）になり、値が文字列なら実行時エラー 424（オブジェクトが必要です）になります。文字列なら `as string` で型を付けてから呼んでください。",
        "const s = (strConv(text, vbNarrow) as string).trim();",
    ),
    e("W0310", "値を返さない経路", "戻り値のある関数に、`return` せずに終わる経路があります（その場合は型の既定値 `0` / `\"\"` / `null` が返ります）。すべての経路で `return` してください。"),
    e("W0311", "使われない式の値", "式の値が使われていません（`a == 1;`、`x + 1;` など）。代入（`=`）のつもりで比較（`==`）を書いていないか確かめてください。"),
    e("W0312", "`typeof` の比較", "`typeof` は VBA の `TypeName` と同じ型名（`\"Long\"`、`\"String\"`、`\"Range\"`）を返します。JavaScript の `\"number\"` / `\"string\"` とは一致しないので、メッセージに示された名前と比較してください。"),
    x(
        "W0313",
        "エラー値かもしれないセルの値をそのまま使っている",
        "`cellValue` 型の値（セルの値 `Range.value` / `value2`、`toArray()` などの要素、`application.vLookup` / `match` / `index`、`evaluate` / `fx`、`cvErr`、それらを返す自分の関数）は、セルのエラー値（`#N/A`、`#DIV/0!` など）のことがあります。VBA ではエラー値を比較・演算・型変換したり、条件に使ったりすると、そのときだけ実行時エラー（13: 型が一致しません）になります。`isError()` で確かめると、その先では `any` に絞り込まれて警告は出ません（`if (isError(v)) continue;`、`if (!isError(v)) { ... }`）。`Excel.errorToNull()` はエラー値を `null` にして `any` を返します（配列なら要素のエラー値を `null` にします。`?? 0` で既定値を付けられます）。値を `any` の変数や引数に入れても警告になります（そこから先で確かめられなくなるため）。値を保持するだけなら、変数・引数・フィールドの型を `cellValue` にしてください。そのまま使うと分かっているなら `as any` と書きます。",
        "const v = ws.range(\"A1\").value;     // v: cellValue\nif (isError(v)) return;\nif (v == \"済\") { ... }              // ここでは v: any\n\nconst rows = Excel.errorToNull(ws.range(\"A1:C9\").toArray());   // any[][]",
    ),
    x(
        "W0315",
        "数値・日付でないことがあるセルの値の変換",
        "セルには人が入力した文字列（数量の列の「十二」、日付の列の「未定」など）やエラー値も入ります。VBA の `cInt` / `cLng` / `cDbl` / `cCur` / `cDec` などは数値にできない文字列で、`cDate` は日付にできない文字列で、そのときだけ実行時エラー（13: 型が一致しません）になり、マクロが途中で止まります。セルの値（`cellValue`）か、それで初期化したローカル変数（`isError()` で確かめた後も）を変換するとき、また数値・日付の型の変数・引数に入れる（`const n: int = v`。暗黙に変換される）ときに警告します。同じ関数で `isNumeric(…)`（`cDate` は `isDate(…)`）か `typeof` で同じ式を確かめていれば警告しません。数値でない文字列を 0 にしてよいなら `val(cStr(v))` を使えます。",
        "const qty = ws.cells(r, 3).value;\nif (!isNumeric(qty)) {\n    ws.cells(r, 9).value = \"数量が数値ではありません\";\n    continue;\n}\ntotal += cLng(qty);",
    ),
    x(
        "W0316",
        "シートの名前の部分一致",
        "シートの名前を `inStr(ws.name, \"照明\") > 0`・`like(ws.name, \"*照明*\")`・`ws.name.includes(\"照明\")`・`startsWith` / `endsWith`・`^…$` のない正規表現で探すと、名前の一部が同じほかのシート（「照明」に対する「照明制御」）にも一致し、どちらを選ぶかはシートの並びで決まります。シートの追加や並べ替えで、別のシートに書き込むようになります。名前全体と比べてください（`ws.name == \"照明\"`、正規表現なら `/^照明$/`）。ブックのシートが分かるときは、一致するシートを示します。",
        "for (const s of thisWorkbook.worksheets) {\n    const ws = s as Excel.Worksheet;\n    if (ws.name == \"照明\") { ... }\n}",
    ),
    x(
        "W0317",
        "`lookAt` のない `Range.find`",
        "`Range.find` の `lookAt` を省くと、前回の検索（VBA の `Find` や Excel の検索ダイアログ）の設定で探します。既定は部分一致（`xlPart`）なので、「数量」で「数量単位」のセルも見つかり、どちらが先かはセルの並びで決まります。セル全体と比べるなら `lookAt: xlWhole` を付けてください。見出しのセルを探すなら `ws.find(\"…\")`（全体の一致。空白の違いは無視する）も使えます。`*` を含む文字列を探すときは警告しません。",
        "const c = ws.range(\"A1:Z1\").find(\"数量\", lookAt: xlWhole);\nconst h = Sheet1.find(\"数量\");",
    ),
    x(
        "W0314",
        "`dbNull`（VBA の `Null`）との比較",
        "VBA の `=` / `<>` は、片方が `Null` だと結果も `Null` になります。`if` / `while` / `for` / `?:` の条件では `==` も `!=` も偽になり、変数に入れたり `&&` / `||` で使ったり返したりすると、実行時エラー 94（Null の使い方が不正です）になります。片方が `dbNull` そのもの、または関数の中で `dbNull` を入れている変数のときに警告します。値が `Null` かどうかは `isNull(v)` で確かめてください（同じ関数で `isNull()` で確かめている変数には警告しません）。",
        "let memo: any = rs.fields(\"memo\").value;\nif (isNull(memo)) memo = \"\";\nif (memo == \"済\") { ... }",
    ),
    x(
        "W0401",
        "修飾されていない Excel の参照",
        "`range(...)`・`cells(...)`・`activeSheet` などをシートやブックを付けずに書くと、そのとき選択されているシート・ブックに対して動きます（ユーザーが別のシートを開いていると、そこに書き込みます）。シートを明示してください。",
        "const ws = Sheet1;\nws.range(\"A1\").value = 1;        // range(\"A1\") ではなく",
    ),
    e("W0440", "`@param` の名前", "ドキュメントコメントの `@param` の名前が、関数の引数にありません。"),
    e("W0441", "ドキュメントコメントがない", "`[lint] require-docs = true` のとき、`export` した宣言にはドキュメントコメント（`/** ... */`）が必要です。"),
    e("W0501", "ジェネリック関数の実装の数", "ジェネリック関数から、型ごとに多くの実装が出力されます（VBA にジェネリクスが無いため）。モジュールが大きくなるので、型を `any` にまとめられないか検討してください。"),
    e("W0510", "Excel 互換レイヤーにないメンバー", "そのメンバーは、Excel を使わずに RAS 上で実行するとき（`ras run`、`ras test`、デバッグ実行）に使う Excel 互換レイヤーにありません。RAS 上で実行すると、実行時エラー 438 になります。互換レイヤーに無いオブジェクト（`Excel.Chart` など）の型を書いたところにも出ます（RAS 上ではそのオブジェクトを得られません）。VBA として Excel で動かす分には問題ありません。RAS 上でも動かすには、Excel 互換レイヤーにあるメンバーで書き換えるか、その部分をテスト・実行の対象から外してください。`ras check --target stand-in` を付けたときにだけ出ます。"),
    e("W0511", "Excel が必要な操作", "その操作（手書き VBA の実行、ファイルの選択ダイアログなど）には Excel が必要です。`application.run` でも、プロジェクトの関数は RAS 上で呼べます。RAS 上の実行では実行時エラー 445 になります。テストでは `mockRun` / `mockGetOpenFilename` など、`ras run` では `--open-file` / `--replace-run` などで置き換えられます。`ras check --target stand-in` を付けたときにだけ出ます。"),
    e("W0512", "RAS 上の実行で作れない COM オブジェクト", "その ProgID の COM オブジェクトは、RAS 上の実行では作れません（実行時エラー 429）。作れるのは `Scripting.FileSystemObject`・`Scripting.Dictionary`・`VBScript.RegExp`・`ADODB.Stream` です（`Excel.Application` は別の Excel になります）。`getObject` に文字列リテラルで書いたクラスも、RAS 上で得られないもの（Excel のもの以外。パスが `\"\"` なら上の作れるもの以外）なら警告します。テストでは `mockCreateObject`、`ras run` では `--replace-object` で、同じメンバーを持つ RAS のクラスに置き換えられます。`ras check --target stand-in` を付けたときにだけ出ます。"),
    e("W0513", "Excel 互換レイヤーがブックに保存しない書式の設定", "`Font`・`Interior`・`Border(s)`・`PageSetup`・`Tab`（シート見出し）の設定のうち、Excel 互換レイヤーがブックに保存しないものです（保存するのは、フォントの名前・大きさ・太字・斜体・下線・取り消し線・色・上付き・下付き、塗りつぶしの色・パターン、罫線の種類・太さ・色、印刷範囲と、用紙・向き・拡大縮小・余白・ヘッダーとフッター・印刷タイトルなどのページ設定、シート見出しの色（`Color`））。設定はエラーにならず、プログラムの実行中は設定した値を読めますが、保存したブックには残らず、ブックにもともとある値も読めません（既定の値になります）。`ThemeColor`・`TintAndShade` などは、`Color` で書き換えると RAS 上でも確かめられます。`ras check --target stand-in` を付けたときにだけ出ます。"),
    e("W0514", "Excel 互換レイヤーで使えない引数の値", "そのメソッドは Excel 互換レイヤーにありますが、指定した引数の値（ユーザー設定リストによる並べ替えなど）には対応していません。RAS 上の実行では実行時エラー 1004 になります。VBA として Excel で動かす分には問題ありません。`ras check --target stand-in` を付けたときにだけ出ます。"),
    x(
        "W0631",
        "`showModal()` で表示するフォームの `unload(this)`",
        "`showModal()` で表示する（`this.close()` を使う）フォームを、コードビハインドの中から `unload(this)` で閉じています。VBA はアンロードしたフォームのモジュール変数を参照するとフォームを読み込み直す（`Initialize` が起きる）ため、`showModal()` が `this.close(値)` の値を返せる保証がありません。`this.close(値)` で閉じてください（値を返さないなら `this.close()`。`show()` で表示したフォームはアンロードされます）。",
        "@on(\"btnCancel.Click\")\nfunction cancel() {\n    this.close();          // unload(this) ではなく\n}",
    ),
    e("W0630", "`fastMode()` の使い方", "`fastMode()` を呼ぶだけでは、関数を抜けるまで元に戻りません。`using _ = fastMode();` と書くと、そのブロックを抜けるときに元の状態に戻ります。関数全体なら `@fast` を付けます。"),
    e("W1410", "RAS 上の実行で動かないもの", "`declare` した DLL の関数など、RAS 上の実行（デバッグ実行・`ras run`・`ras test`）では使えないものを使っています。VBA にビルドして Excel で動かす分には問題ありませんが、RAS 上の実行では呼び出した時点で実行時エラー 445 になります。"),
];

pub fn find(code: &str) -> Option<&'static Entry> {
    let code = code.trim().to_uppercase();
    ENTRIES.iter().find(|e| e.code == code)
}

/// The English (title, explanation, example) of an entry.
fn english(entry: &Entry) -> (&'static str, &'static str, &'static str) {
    match EN.iter().find(|e| e.0 == entry.code) {
        Some(&(_, title, body, example)) => (title, body, example.unwrap_or(entry.example)),
        None => (entry.title, entry.body, entry.example),
    }
}

/// The title, the explanation and the example of an entry in the display language.
fn localized(entry: &Entry) -> (&'static str, &'static str, &'static str) {
    if ras_i18n::is_ja() {
        (entry.title, entry.body, entry.example)
    } else {
        english(entry)
    }
}

pub fn text(entry: &Entry) -> String {
    let (title, body, example) = localized(entry);
    if !ras_i18n::is_ja() {
        let kind = if entry.code.starts_with('W') {
            "warning"
        } else {
            "error"
        };
        let mut out = format!("{} — {title} ({kind})\n\n{body}\n", entry.code);
        if !example.is_empty() {
            out.push_str("\nExample:\n");
            for line in example.lines() {
                out.push_str(&format!("    {line}\n"));
            }
        }
        return out;
    }
    let kind = if entry.code.starts_with('W') {
        "警告"
    } else {
        "エラー"
    };
    let mut out = format!("{} — {title}（{kind}）\n\n{body}\n", entry.code);
    if !example.is_empty() {
        out.push_str("\n例:\n");
        for line in example.lines() {
            out.push_str(&format!("    {line}\n"));
        }
    }
    out
}

/// `ras explain` without a code: the codes and what they are about.
pub fn list() -> String {
    ENTRIES
        .iter()
        .map(|e| format!("{}  {}\n", e.code, localized(e).0))
        .collect()
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The codes written in the sources of the compiler, the user forms and the CLI.
    fn codes_in(dir: &std::path::Path, out: &mut std::collections::BTreeSet<String>) {
        for entry in std::fs::read_dir(dir).unwrap().flatten() {
            let path = entry.path();
            if path.is_dir() {
                codes_in(&path, out);
            } else if path.extension().is_some_and(|e| e == "rs") {
                let text = std::fs::read_to_string(&path).unwrap();
                let bytes = text.as_bytes();
                for i in 0..bytes.len().saturating_sub(6) {
                    if bytes[i] == b'"'
                        && (bytes[i + 1] == b'E' || bytes[i + 1] == b'W')
                        && bytes[i + 2..i + 6].iter().all(u8::is_ascii_digit)
                        && bytes[i + 6] == b'"'
                    {
                        out.insert(text[i + 1..i + 6].to_string());
                    }
                }
            }
        }
    }

    #[test]
    fn every_entry_is_translated() {
        let japanese = |s: &str| {
            s.chars()
                .any(|c| matches!(c, '\u{3040}'..='\u{30ff}' | '\u{3400}'..='\u{9fff}' | '\u{ff00}'..='\u{ffef}'))
        };
        for e in ENTRIES {
            let n = EN.iter().filter(|x| x.0 == e.code).count();
            assert_eq!(n, 1, "{}: {n} English entries", e.code);
            let (title, body, example) = english(e);
            for s in [title, body, example] {
                assert!(
                    !japanese(s),
                    "{}: the English text has Japanese: {s}",
                    e.code
                );
            }
        }
        for x in EN {
            assert!(
                find(x.0).is_some(),
                "{} is translated but not explained",
                x.0
            );
        }
    }

    #[test]
    fn every_code_is_explained() {
        let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR")).join("..");
        let mut codes = std::collections::BTreeSet::new();
        for dir in ["ras-compiler/src", "ras/src", "ras-form/src"] {
            codes_in(&root.join(dir), &mut codes);
        }
        let missing: Vec<&String> = codes.iter().filter(|c| find(c).is_none()).collect();
        assert!(missing.is_empty(), "no `ras explain` entry for {missing:?}");
        let mut seen = std::collections::BTreeSet::new();
        for e in ENTRIES {
            assert!(seen.insert(e.code), "{} is explained twice", e.code);
        }
    }
}
