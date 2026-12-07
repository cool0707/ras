---
title: プロジェクトの構成
description: RAS のプロジェクトのフォルダー、ras.toml、ファイルと VBA のモジュールの対応、import、プロジェクトの間で共有するモジュール。
---

## フォルダー

```
myproject/
  ras.toml
  src/            *.ras（標準モジュール。ファイルごとに 1 つ）
  objects/        シート・ThisWorkbook のモジュール（<コード名>.ras、ThisWorkbook.ras）
  forms/          ユーザーフォームのデザイン（*.form.json）とコードビハインド（*.ras）
  types/          追加の型定義（*.d.ras）
  test/           テスト（*.test.ras）とテスト用のヘルパー・フィクスチャ。ブックには入らない
  vba/            ブックから取り出した手書きの VBA
  build/          生成物（.bas / .cls / .rasmap、デバッグ実行・テストの JavaScript、実行結果のブック、バックアップ）
```

`build/` の中のファイルは `ras build` / `ras run` / `ras test` が作り直すので、直接編集しません。

## ファイルとモジュール

RAS のファイルと VBA のモジュールは一対一に対応します。

| ファイル | VBA のモジュール |
|---|---|
| `src/main.ras` | 標準モジュール `Main`（ファイル名から。`mod_util.ras` → `ModUtil`） |
| `class` の宣言（どのファイルでも） | クラスごとのクラス モジュール（`<クラス名>.cls`。1 つのファイルに複数書ける） |
| `objects/Sheet1.ras` | コード名 `Sheet1` のシートのモジュール（[シートとブックのコード](sheets.md)） |
| `objects/ThisWorkbook.ras` | `ThisWorkbook` |
| `forms/frmInput.ras` と `forms/frmInput.form.json` | ユーザーフォーム `frmInput`（[ユーザーフォーム](forms.md)） |
| RAS標準ライブラリ | 使ったときだけ `RAS_Range`・`RAS_Fs` など |

関数・変数・コードの無い `.ras` ファイルからは、VBA のモジュールを生成しません。

## import

ほかのモジュールの `export` は、プロジェクトのフォルダーからのパスで `import` します。`src/` の標準モジュールは、シートのコード名と同じく `import` なしでモジュール名でも呼べます（`Main.hello()`）。

```typescript
// src/report.ras
import { formatYen } from "src/util";
import * as fs from "fs";                    // RAS標準ライブラリ

export function writeReport(p: string) {
    fs.writeText(p, formatYen(1200));
}
```

```typescript
// src/util.ras
export function formatYen(n: int): string {
    return format(n, "#,##0") + " 円";
}
```

RAS標準ライブラリは `import * as fs from "fs"`（`path`・`csv`・`json`・`xml`）、`import { Dialog } from "dialog"` のように取り込みます。Range・シート・ブック・文字列・配列の拡張メソッドはインポートしなくても使えます。

## ras.toml

```toml
[project]
name = "SalesReport"
workbook = "SalesReport.xlsm"   # 書き込み先・Excel なしの実行に使うブック

[build]
opt-level = 1           # 0: 展開なし / 1: ループ内自動展開 / 2: 積極的
erl = true              # 行番号付与（エラーの .ras の位置）

[pack]
backup-generations = 5
web = false             # true: RAS on web 用にソースをブックに埋め込む（ras pack --web と同じ。RAS on web のページ）

[sync]
pull-unmanaged = true   # 同期・ras pack のときに、ブックの手書きの VBA を RAS に変換して取り込む
sheet-files = true      # 同期のときに、ファイルの無いシート・ThisWorkbook に objects/ のファイルを作成する

[lint]
stand-in = false        # true: Excel なしの実行で使えない API を常に警告する

[test]
include = ["test/**/*.test.ras"]
timeout-ms = 10000
```

すべての項目は [言語仕様](spec.md) の §15.2 にあります。

## ほかのプロジェクトとモジュールを共有する

いくつかのプロジェクト（同じ作りのマクロなど）で同じモジュールを使うときは、モジュールを 1 つのフォルダーに置き、各プロジェクトの `ras.toml` の `[[shared]]` で取り込みます。ファイルを写し合わずに済み、直すところは 1 か所になります。

```
work/
  common/         どのプロジェクトでも使うモジュール
    str.ras
  form2e/         様式2E のプロジェクトで使うモジュール
    layout.ras
  checker-a/      プロジェクト（ras.toml・src/・...）
  checker-b/
```

```toml
# checker-a/ras.toml
[[shared]]
path = "../common"          # ras.toml のフォルダーからのパス

[[shared]]
path = "../form2e"
into = "src/form2e"         # プロジェクトの中での場所（省略時は "src"）
```

共有するファイルは、`into` の場所にある `src/` のファイルとして扱います。`../common/str.ras` は `src/str.ras` として `import { padLeft } from "src/str"` で取り込み、モジュール名 `Str` でも呼べます。ビルド・`ras pack`・同期・`ras run`・`ras test`・デバッグ実行・エディタで、プロジェクトのファイルと同じに扱います。

- 共有するファイルの中の `import` も、プロジェクトの中でのパス（`"src/str"`）で書きます。同じフォルダーは、どのプロジェクトでも同じ `into` で取り込みます。
- エラーの位置・テストの結果は、共有するファイルを実際の場所で示します（`../form2e/layout.ras:2:12`）。
- 共有できるのは `src/` のモジュールと型定義（`.d.ras`）です。テストは各プロジェクトの `test/` に置きます。
- VBE で共有するモジュールに足したコードは、共有するフォルダーのファイルに取り込まれ、ほかのプロジェクトにも入ります。

詳しくは [言語仕様](spec.md) の §15.2.1 にあります。

## 型定義の追加（types/）

`ras.toml` の `workbook` を指定しないときのシートのコード名や、手書きの VBA・外部のライブラリの型は、`types/*.d.ras` に宣言します（[examples/sales-report](../../../examples/sales-report) の `types/sheets.d.ras`）。同梱の型定義は [型定義（Excel・VBA）](../types/excel.md) にあります。

参照設定で使う COM ライブラリ（ADODB・社内の DLL など）の型定義は、`ras typegen` でタイプ ライブラリから作れます（仕様 §15.3）。タイプ ライブラリのファイル（`.tlb`、またはそれを持つ `.dll` / `.olb` / `.ocx` / `.exe`）を読むだけなので、Windows 以外でも動きます。

```sh
ras typegen "C:/Program Files/Common Files/System/ado/msado15.dll"   # types/ADODB.d.ras
ras typegen mylib.tlb -o types/my.d.ras
```

```typescript nocheck
const cn = new ADODB.Connection();        // VBA: Set cn = CreateObject("ADODB.Connection")
cn.Open("Provider=...");
```

- ライブラリの名前の `declare namespace` に、列挙型・インターフェイス（プロパティとメソッド。綴りはタイプ ライブラリのまま）・クラス（coclass）を書きます。説明（helpstring）は JSDoc になります。
- 生成する VBA は遅延バインディング（変数は `Object`、列挙値は数値）なので、ブックに参照設定は要りません。クラスは `@progId ライブラリ名.クラス名` の ProgID で `CreateObject` します。ProgID が違うクラス・作成できないクラスは、生成したファイルの `@progId` を直すか消してください。
- 構造体（`struct`）と、ほかのライブラリの型（stdole の `IPictureDisp` など）は `any` になります。
