# ほかの表計算ソフトのテストでの確認（LibreOffice / ONLYOFFICE / ibisOffice）

RAS on web（`web/` のアプリ）の数式の計算を、LibreOffice・ONLYOFFICE・ibisOffice のリポジトリにあるテストで確かめた記録です。
動かし方は [tools/compat-tests](../tools/compat-tests/README.md) です。

- 行った日: 2026-12-17
- RAS: `3749428`（PR #255 のマージ）。`web/pkg` の wasm（ページが使うものと同じ）を Node から使い、数式はセルに入力したとき（`Formula2`）と同じ経路で計算
- テストの元
  - LibreOffice core `a15d10e`（`sc/qa/unit/data/functions`、`.fods` 516 個）。xlsx への変換は LibreOffice 24.2.7.2
  - ONLYOFFICE sdkjs `v9.2.0.100`（`tests/cell/spreadsheet-calculation/FormulaTests.js`。これより新しい版にはテストがありません）
  - ibisOffice `3eb7355`（`crates/ibis-calc/tests/data` の、Excel で測った表）

## 結果のまとめ

| テスト | 件数 | 合格 | 合格率 | 修正後（下の「修正したもの」） |
|---|---:|---:|---:|---:|
| LibreOffice（判定の行） | 13,661 | 11,024 | 80.7% | 11,008（80.6%） |
| LibreOffice（ファイル全体の `Sheet1!B3`） | 516 | 247 | 47.9%（LibreOffice 自身は 456） | 258 |
| ONLYOFFICE（assert） | 14,067 | 13,477 | 95.8% | 13,480（95.8%） |
| ibisOffice（Excel で測った表の行） | 3,522 | 1,655 | 47.0% | 2,307（65.5%） |

修正後の LibreOffice と ONLYOFFICE で不合格が増えた行は、日本語版の Excel に合わせた結果です（「修正したもの」の最後）。

それぞれの期待値の意味が違うので、合格率をそのまま比べることはできません。

- LibreOffice と ONLYOFFICE の期待値は、そのソフトの動作です。不合格には、RAS が Excel どおりでそのソフトが違うもの（下の「RAS が Excel どおりのもの」）が多く含まれます。
- ibisOffice の表は Excel（Windows / Mac、日本語版）で測った値で、Excel と比べられるのはこれだけです。ただし、ibisOffice が直した不具合の回帰テストなので、新しい Excel の機能の細部に偏っています。

### LibreOffice

失敗した行の分類（`lo-analyze.mjs`）:

| 分類 | 行 | 中身 |
|---|---:|---|
| LibreOffice の値と相対 1e-6 以内 | 639 | 判定の式が 15 桁で比べるため。うち 318 行は BESSELK |
| LibreOffice だけの関数 | 178 | `ORG.LIBREOFFICE.*`・`ORG.OPENOFFICE.*`（WEEKS・EASTERSUNDAY・ROUNDSIG など） |
| 計算されない（RAS が知らない） | 524 | ほとんどが LibreOffice だけの関数（`B`・`CHISQDIST`・`CHISQINV`・`FORECAST.ETS.MULT`）と、xlsx にない形（`~` の参照演算子、パスの外部参照、わざと壊した式） |
| LibreOffice は値で、RAS はエラー | 785 | 下を参照 |
| LibreOffice はエラーで、RAS は値 | 111 | |
| 値が違う | 394 | |
| 値は同じで判定が違う | 6 | |

精度の違い（1e-6 以内）と、LibreOffice だけの関数・xlsx にない形を除くと、合格率は約 90%（11,669 / 12,959）です。

分野ごと:

| 分野 | ファイル | `B3` が TRUE | 判定の行 | 合格 |
|---|---:|---:|---:|---:|
| addin | 49 | 8 | 2,290 | 1,584（69.2%） |
| array | 15 | 10 | 520 | 398（76.5%） |
| database | 12 | 0 | 91 | 78（85.7%） |
| date_time | 32 | 10 | 488 | 366（75.0%） |
| financial | 51 | 20 | 1,126 | 789（70.1%） |
| fods | 5 | 2 | 94 | 92（97.9%） |
| information | 20 | 10 | 176 | 147（83.5%） |
| lambda | 8 | 0 | 16 | 10（62.5%） |
| logical | 9 | 4 | 143 | 131（91.6%） |
| mathematical | 79 | 56 | 1,424 | 1,267（89.0%） |
| spreadsheet | 45 | 17 | 1,542 | 1,396（90.5%） |
| statistical | 147 | 80 | 4,604 | 3,692（80.2%） |
| text | 44 | 30 | 1,147 | 1,074（93.6%） |

「LibreOffice は値で、RAS はエラー」の多くは、分析ツールの関数（IMSIN・BESSELJ・BIN2DEC・EFFECT など）に範囲を渡した配列数式です（`{=IMSIN(N1:N12)}`。RAS は `#VALUE!`）。
Excel も同じく `#VALUE!` です（下の「Excel で確かめたもの」）。

### ONLYOFFICE

537 個のテストのうち、最後まで動いたのは 427 個です。69 個は ONLYOFFICE の内部（`Asc.editor`・`CCellWithFormula`・定義名のオブジェクトなど）を呼ぶところで、41 個は例外で止まりました（それまでの assert は数えています）。

失敗した 590 個のうち 58 個は数値の相対 1e-9 以内の違い（`strictEqual` で最後の桁を比べるもの）で、これを除くと合格率は 96.2% です。
失敗の多いテストは XMATCH（51）・ACCRINT（46）・FORECAST.ETS（35）・VDB（22）・SEQUENCE（22）・CELL（19）・OFFSET（17、ONLYOFFICE の参照のオブジェクトを読むもの）などです。

### ibisOffice

| 表 | 行 | 合格 | 修正後 |
|---|---:|---:|---:|
| `lambda_refs_excel.tsv` | 602 | 371 | 555 |
| `groupby_funcs_excel.tsv` | 125 | 60 | 86 |
| `excel_round2.tsv` | 123 | 34 | 74 |
| `lambda_array_call_excel.tsv` | 277 | 19 | 19 |
| `percentof_relative_excel.tsv` | 108 | 2 | 108 |
| `pivotby_sort_excel.tsv` | 112 | 4 | 112 |
| `function_args_excel.tsv` | 495 | 106 | 106 |
| `function_array_args_excel.tsv` | 144 | 45 | 45 |
| `array_args_excel.tsv` | 480 | 146 | 146 |
| `n_t_arrays_excel.tsv` | 36 | 36 | 36 |
| `k0121_excel_text.tsv` | 204 | 197 | 204 |
| `issue294_text_roundtrip.tsv`（TEXT） | 272 | 260 | 272 |
| `issue294_text_roundtrip.tsv`（文字列から日付） | 272 | 115 | 272 |
| `issue294_text_roundtrip.tsv`（もう一度 TEXT） | 272 | 260 | 272 |

修正前は、不合格の約 3 分の 2（約 1,200 行）が関数を値として渡す式（`LET(fx,SUM,fx(1,2))`、`GROUPBY(...,HSTACK(SUM,MAX))`、`PIVOTBY(...,PERCENTOF,...)` など）でした。
修正後に残る不合格の大半も、関数を値として扱う式（`LET(f,SUM,f(A1:A3))`、`LAMBDA(f,f(A1:A3))(SUM)`、`TYPE(SUM)`、`HSTACK(SUM,MAX)` を値として使う式、`lambda_array_call`・`function_args` などの表）です。

## 見つかった違い

### Excel と違うことが確かなもの

Excel で測った値（ibisOffice の表）と違うもの、または Excel の動作がはっきりしているもの。どれも RAS on web のエンジンで再現を確かめました。

1. **日本語の日付の文字列を日付にしない**: `--"2032年9月28日"`・`DATEVALUE("2032年9月28日")`・`--"9月28日"`・`--"令和14年9月28日"`・`--"R14/9/28"`・`--"2032/9"`・`--"32/9/28"`（1932 年）が `#VALUE!`。セルに `2032年9月28日` と入力しても文字列のまま。Excel（日本語版）はどれも日付にします（ibisOffice の表で 157 行）
2. **表示形式の `ge` の後に `-`**: `TEXT(日付,"ge-m/d")` が `Re-9/28`（Excel は `R14-9/28`）。`e-` を指数の書式として読んでいるようです（`ge.m.d` は正しい）
3. **LAMBDA の引数に範囲を参照として渡さない**: `MAP(A1:A3,LAMBDA(x,ROW(x)))` が `#VALUE!`（Excel は 1, 2, 3）、`ISREF(x)` が FALSE、`CELL("address",x)` が `#VALUE!`
4. **関数を値として渡せない**: `LET(fx,SUM,fx(1,2))`・`GROUPBY(...,HSTACK(SUM,MAX))`・`REDUCE(0,{1,2,3},HSTACK(SUM,MAX))` など（Microsoft 365 の機能）
5. **PIVOTBY の小計と PERCENTOF**: `row_total_depth` / `col_total_depth` が 2 のときの小計、`PERCENTOF` の `relative_to`、集計値での並べ替え
6. **GROUPBY / PIVOTBY の合計の見出し**: 日本語の表示でも `Total` / `Grand Total`（Excel の日本語版は `合計` / `総計`）
7. **標準偏差と分散の桁落ち**: `STDEV.P(1E+30,1E+30,1E+30)` が 140737488355328（Excel は 0）。STDEV・STDEV.S・STDEVA・STDEVP・STDEVPA・VAR 系も同じ（`DEVSQ` は 0 で正しい）
8. **保存値の無い数式が、定義されていない名前を使うと計算されない**: ブックを開いたとき、`=ISERR(undefined)` のセルが空のまま（入力し直すと TRUE）。Excel 以外が書いたブック（保存値の無いもの）で起きます
9. **CODE と LENB**: 異体字セレクターや結合文字を含む文字の `CODE` が 63（`?`）、`LENB` の数え方（ibisOffice の表で 7 行）

### 修正したもの

上の 1〜3 と 5〜9 は、spreadsheet-core（cool0707/spreadsheet-core#43）と RAS（`ras-workbook` で日本語版の動作を選ぶ）で直しました。4 は一部だけです。

1. 日本語の日付: 元号（`令和`・`R`・`元年`）、`年月日`、`32/9/28`（2 桁の年）、`2032/9`、`9-28`（今年）、`20:` のような時刻を Excel の日本語版と同じに読み、同じ表示形式を付けます
2. `ge-m/d`・`ge+m` の `e` は元号（`0.0E-0` は指数のまま）
3. MAP・REDUCE・SCAN・BYROW・BYCOL は範囲を参照として LAMBDA に渡します。TAKE・DROP も参照を返します（`CELL("address",TAKE(A1:C3,-1))` は `$A$3`）。CELL はエラーを渡されるとそのエラーを返し、IFERROR・IFNA は参照ではなく値を返します（`ISREF(IFERROR(A1:A3,0))` は FALSE）
4. GROUPBY / PIVOTBY の関数に `HSTACK(SUM,MAX)`・`VSTACK(SUM,MAX)` を渡せます。`PERCENTOF` も使えます。そのほかの「関数を値として渡す」式は直していません（下の「直していないもの」）
5. PIVOTBY の小計（`total_depth` 2 と負の値）、集計値での並べ替え、`PERCENTOF` の `relative_to`（0〜4）、Excel が `#VALUE!` にする並べ替えの番号と `field_relationship`
6. 合計の見出しは `合計` / `総計`
7. STDEV・VAR 系は 2 回に分けて二乗和を計算します（`STDEV.P(1E+30,1E+30,1E+30)` は 0）
8. 保存値の無い数式は、定義されていない名前を使っていても計算します（`#NAME?`）
9. LENB・LEFTB・MIDB・FINDB などは CP932（Shift_JIS）のバイト数で数え、CODE は全角の文字に JIS コードを返します（`CODE("か")` は 9259）

日本語版の Excel に合わせたため、ほかのソフトのテストで不合格が増えたもの:

- LibreOffice の FINDB・SEARCHB・REPLACEB の 42 行: ハングルの字母（`ᄫ` など）を 2 バイトと数える期待値です。CP932 に無い文字は、日本語版の Excel では 1 バイトです
- ONLYOFFICE の `DAYS("3/15/11","2/1/11")`: 日本語版の Excel は `2/1/11` を 2002 年 1 月 11 日と読むので 3,350 です（期待値の 42 は英語版の読み方）

### 直していないもの

- 関数を値として扱う式: `LET(f,SUM,f(1,2))`、`LAMBDA(f,f(A1:A3))(SUM)`、`TYPE(SUM)`（Excel は 128）、`CHOOSE(1,SUM,MAX)` や `IF(TRUE,SUM,MAX)` を関数として渡す式、`HSTACK(SUM,MAX)` を値として使う式（Excel は `#CALC!`）、`GROUPBY(...,SUMSQ)` のような集計関数以外の関数。値の種類に「関数」を足す必要があります
- PIVOTBY の `field_headers` 3 で、列の項目の見出しの行
- `MAP(A1:A3,ISREF)` のように、関数の名前を LAMBDA の代わりに渡す式

### Excel で確かめたもの

以前「Excel での確認が要るもの」としていた項目を、Excel for the web（日本語）と Excel 2021（Windows、日本語）で確かめました（2026-12-18）。違ったものは cool0707/spreadsheet-core#44 で直しました。

- **分析ツールの関数に範囲を渡す**（`BESSELJ(A1:A3,1)`・`IMSIN`・`BIN2DEC`・`EDATE`・`EFFECT`・`ISEVEN`・`WORKDAY`・`ERF`・`CONVERT` など）: 2 セル以上の範囲は配列にならず `#VALUE!` 1 つ、1 セルの範囲は計算、配列（`A1:A3+0`、`{1,2,3}`）は配列で返す。RAS はもとから同じ
- **TIMEVALUE**: `"4PM"`・`"12:00am"`・`"4:00PM"`・`"12am"` は `#VALUE!`（`"4 PM"`・`"12:00 am"` は計算）。RAS はもとから同じ
- **LCM と GCD**: `LCM(6,)` は 6 で同じ。最初の引数を省いた `LCM(,6)`・`GCD(,6)`・`LCM(,)` は `#N/A`（RAS は値を返していた。直した）
- **BINOM.INV と CRITBINOM**: alpha と確率は 0 と 1 を含まない（`BINOM.INV(125,0.4,1)`・`(10,0.5,0)`・`(10,0,0.5)` は `#NUM!`）。`BINOM.INV(125,0.4,0.9999999999999999)` は 94: Excel は数式の中の 16 桁以上の数を 15 桁に**切り捨て**ます（RAS は四捨五入して 1 にしていた。セルへの入力・`--"…"`・VALUE も同じく切り捨てるよう直した）
- **ACCRINT**: ONLYOFFICE の期待値 216.94 が Excel の値でした。Excel の計算はヘルプの説明と違い、`calc_method` が FALSE でも発行日からの利息に近い値を返し、初回利払日が受渡日より何期も後だと負になることもあります。ランダムな 2,400 通りを Excel 2021 で測って計算方法を割り出し、2,369 通りが一致します（残りは初回利払日が 29・30 日のときなどで、数日分の違い）。`ACCRINT(1,…)` は Excel 2021 が 0、Excel for the web が `#VALUE!` で、RAS は 0
- **FORECAST.ETS**: Excel for the web（無料版）はどの値でも `#N/A` を返し、計算しません。Excel 2021 の値と RAS は 0.1〜2.6% 違います（平滑化の係数の推定が違う。`FORECAST.ETS.STAT` で Excel は 0.251/0.001/0.001、RAS は 0.678/0/0）。予測の関数なので直していません

確かめる途中で見つかり、直したもの:

- **ARRAYTOTEXT にエラーを 1 つ渡す**: `ARRAYTOTEXT(1/0)` や 1 セルの参照のエラーはそのエラー（RAS は文字列 `"{#DIV/0!}"`）。配列の中のエラーは文字列のまま
- **数を文字列にするとき**（`&`・CONCAT・TEXTJOIN・ARRAYTOTEXT・VALUETOTEXT）: 15 桁で、16 桁目からがちょうど半分なら切り捨て（`(1E15-0.5)&""` は `999999999999999`）、20 文字までは小数で書く（`(2^53)&""` は `9007199254740990`、`(1.5E-10)&""` は `0.00000000015`、`(2/3*1E-4)&""` は `6.66666666666667E-05`）。複素数の関数と数式の表示は、半分なら切り上げ、21 文字まで小数（`=1E20` は `=100000000000000000000` と表示）。Excel 2021 と Excel for the web で 62 通りが同じでした

そのほか、BESSELJ は Excel のほうが 1e-10 ほどずれていて、RAS のほうが正確です。

### RAS が Excel どおりのもの（そのソフトの期待値が違う）

LibreOffice / ONLYOFFICE の不合格のうち、Excel の動作がはっきりしていて RAS がそれに合っているものの例です。

- 論理値は数ではない: `ISNUMBER(TRUE())` は FALSE、`TYPE(TRUE())` は 4、`IF(TRUE(),TRUE())` は TRUE、`SWITCH(TRUE,1,...)` は一致しない（LibreOffice は論理値を数として扱う）
- 1900 年の日付: `YEAR(1)` は 1900、`MONTH(1)` は 1、`EOMONTH(0,1)` は 59、`DATE(0,12,31)` は 366、`YEAR(-1)` は `#NUM!`
- `PERCENTRANK(...)` は桁を切り捨てる（0.666。LibreOffice は四捨五入で 0.667）
- 条件の文字列は正規表現ではない（`COUNTIF(...,".+")`、データベース関数の `[E-F].*`、`SEARCH("a|b",...)`）。`COUNTIF` はセル全体との一致
- `ENCODEURL` は `.` を変えない、`ADDRESS` のシート名の区切りは `!`
- `TBILLPRICE`・`PRICEDISC` などは Microsoft のヘルプの例と一致（LibreOffice の期待値は日数の数え方が違う）
- `POWER(0,0)` は `#NUM!`、`KURT` の 4 個未満は `#DIV/0!`、`DROP(1,1)`・`RANDARRAY(0,0)` は `#CALC!`、`SUBSTITUTE("abcaaabca","a","",10)` は元の文字列、`MODE(9,1,5,1,9,5,6,6)` は 9（ONLYOFFICE の期待値は違う）

## ページでの確認

LibreOffice の 516 個のファイル（数式の保存値を取り除いたもの）を、ビルドしたページ（`web/dist` の `app/`）で Chromium から開き、ページが表示する `Sheet1!B3` を読みました（`run.sh --web`）。
