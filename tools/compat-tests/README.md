# ほかの表計算ソフトのテストで RAS on web を確かめる

LibreOffice・ONLYOFFICE・ibisOffice のリポジトリにある数式のテストを、RAS on web のブックのエンジン（`web/pkg` の wasm。ページが使うものと同じ）で動かします。
結果と見つかった違いは [docs/compatibility-tests.md](../../docs/compatibility-tests.md) にまとめています。

ほかの `tools/` と違い、Excel は使いません（Linux で動きます）。

## 何を動かすか

| 元 | テスト | 動かし方 | 判定 |
| --- | --- | --- | --- |
| LibreOffice（`sc/qa/unit/data/functions`） | 関数ごとの `.fods`（516 個） | LibreOffice で `.xlsx` にし（`soffice --convert-to`）、数式のセルの保存値を取り除いて（`strip_values.py`）、RAS で開いてすべての数式を計算させる | LibreOffice の `functions_test.cxx` と同じ。`Sheet1!B3` がファイル全体の結果、2 枚目からのシートの「Correct」列の空でないセルが 1 行ずつの結果（TRUE / 1 なら合格） |
| ONLYOFFICE（sdkjs の `tests/cell/spreadsheet-calculation/FormulaTests.js`） | QUnit のテスト 537 個（assert 約 1.4 万） | テストのファイルをそのまま Node の `vm` で動かす。ONLYOFFICE の `parserFormula` とワークシートを、RAS のブックのセルに数式を入力して値を返す代わりのもの（`oo-run.mjs`）にする | テストの assert。ONLYOFFICE の内部の関数（`WorkbookView`、`yearFrac` など）を呼ぶテストはそこで止まり、「動かせない」として数える（それまでの assert は数える） |
| ibisOffice（`crates/ibis-calc/tests/data/*.tsv`） | Excel（Windows / Mac、日本語）で測った数式と結果の表 | ibisOffice のテストと同じデータのシート（A1:A3 = 10,20,30 など）に数式を入力し、こぼれた範囲を読む | Excel の値と同じか |

どれも、数式はセルに入力したとき（`Range.Formula2`、動的配列）と同じ経路で計算します。

### 変換で直していること（LibreOffice）

LibreOffice の `.xlsx` の書き出しには次の問題があり、そのままでは RAS の違いと区別できないため、`strip_values.py` が数式を直します。

- Excel 2021 以降の関数（`XLOOKUP`・`LET`・`LAMBDA` など）を `com.microsoft.xlookup(` のように書き出す。→ `_xlfn.XLOOKUP(` にする
- テストの判定の式が LibreOffice だけの `ORG.LIBREOFFICE.ROUNDSIG` を使う（5,333 個）。→ 同じ丸めを Excel の関数（`LET`・`ROUND`・`LOG10`）で書いたものにする

書き出した後に LibreOffice 自身でも合格しない行（`~` の参照演算子・パスの外部参照など、xlsx にない形）は、数に入れません。

## 実行

必要なもの: Node.js、Python 3、LibreOffice（`soffice`）、git、`web/pkg`（無ければ `npm run wasm` を実行します。Rust と wasm-bindgen-cli が必要。[web/README.md](../../web/README.md)）。
`--web` には Playwright と Chromium も要ります。

```sh
sh tools/compat-tests/run.sh          # 取得・変換・実行
sh tools/compat-tests/run.sh --web    # LibreOffice のファイルを、ビルドしたページ（web/dist の app/）でも開いて Sheet1!B3 を比べる
```

テストの元は `out/src/` に、固定した版（`run.sh` の `LO_COMMIT` など）を取得します。結果は `out/results/` の JSON です。

- `lo.json`: ファイルごとの `ok`（RAS での `Sheet1!B3`）・`loOk`（LibreOffice の保存値での `Sheet1!B3`）・`rows`・`failed`（行・数式・RAS の値・期待値・LibreOffice の値）
- `oo.json`: テストごとの `asserts`・`failed`・`stopped`（止まった理由）
- `ibis.json`: 表ごとの `total` と `failed`（数式・Excel の値・RAS の値）

失敗の分類は `node tools/compat-tests/lo-analyze.mjs out/results/lo.json`（`--files` でファイルごと、`--kind "<分類>"` でその分類の行）と、`node tools/compat-tests/oo-analyze.mjs out/results/oo.json`（`--tests`・`--list`）で見られます。

## 見方の注意

- LibreOffice と ONLYOFFICE の期待値は、それぞれのソフトの動作です。Excel と違うもの（LibreOffice の論理値が数であること、2 桁の年、正規表現の条件など）も多く、不合格がそのまま RAS の誤りではありません。Excel で測った値は ibisOffice の表だけです。
- ONLYOFFICE の数値の多くは `strictEqual` で、最後の桁の違いも不合格になります。`oo-analyze.mjs` は相対 1e-9 以内のものを分けて数えます。
- ibisOffice の表の多くは、ibisOffice が直した不具合の回帰テストで、新しい Excel の機能（関数を値として渡す、PIVOTBY の小計など）の細部に偏っています。
