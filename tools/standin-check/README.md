# Excel 互換レイヤーを Excel と突き合わせる

同じ RAS のプログラムを、Excel 互換レイヤー（`ras_book.node`、仕様 §14.10.8）と本物の Excel（`ras_com.node` でのデバッグ実行）で動かし、`debug.print` の出力と、実行後のブック（`ras book diff`）を比べます。ロードマップの 11 にあたります。

## 何を比べるか

- `cells/src/main.ras`・`tools.ras`: 自動テスト（`crates/ras-book/tests/excel.rs`、`crates/ras-compiler/tests/js_backend.rs` の `SCRIPTING`）と同じシナリオ。
- `cells/src/probe.ras` と `Probe.bas`: 同じ問いを 1 行ずつ出力するもの。`Probe.bas` は Excel の中の VBA として実行するので、互換レイヤー・COM 経由のデバッグ実行・VBA の 3 つを比べられます（コピーが解除される操作、貼り付け後の選択範囲、`Union`、入力した値の型と表示形式、`TypeName`、正規表現のエラー番号）。
- `shapes/`: 図形・コントロール・メモ（ロードマップの 19・30）。スクリプトが Excel で作るブック（`New-ShapesSeed`: 種類の違う図形、名前を変えた図形、Excel の名前に似せた名前の図形、グループ、`Placement` の 3 種類、フォームコントロール 3 つ、ActiveX コントロール 2 つ、行の順と違う順に作ったメモ）で、名前・`Shapes` の順・位置と大きさ・`TopLeftCell` / `BottomRightCell` を、行・列の挿入と削除、セルの挿入と削除、行の高さ・列の幅・非表示の変更、メモの追加と削除の後に出力します。
- `vba/`: ブックの VBA をそのまま動かす（`ras run --vba`、仕様 §14.10.12。ロードマップの 82）。`*.bas` を Excel が作ったブックに取り込み、Excel では `Debug.Print` をファイルへの `Print #`（同じ書式で出力する）に置き換えて実行し、受け取った行と実行後のブックを、同じブックを `ras run --vba` で動かした結果と比べます。行は、`Debug.Print` が数値の前後に入れる空白と `,` の桁位置まで比べます（`Printing.bas`）。`Habits.bas` は、実際のブックが書いていたもの（日付と数値の比較、プロシージャの説明の `Attribute`、ほかのモジュールの関数を文として呼ぶもの、`ReDim` する `ByRef` の配列の引数、`&` でつなぐ真偽値）です。`Implicit.bas` は `Option Explicit` の無いモジュール、`Ending.bas` は `End`（Excel の `Run` は 0x800A9C68 で失敗するが、出力は残る）、`Compare.bas`・`Binary.bas` は `Option Compare Text`、`Lifetimes.bas` と `Guard.cls`（クラス モジュールは `*.cls`）は `Class_Terminate` の呼ばれる時点、`Records.bas` は大きさを指定した配列のフィールドを持つ `Type`（境界、要素、コピー）、`OfficeParts.bas` は `DataObject`・`UserForms`・`CommandBars`（`PutInClipboard` は、外から動かす Excel では Windows がクリップボードを開かせないことがあるので比べない）です。`expected.txt` は Excel が出力するはずの行（各エントリーの `== モジュール.プロシージャ` の下。ハンドラが捕まえなかったエラーは `error <番号>`）で、`cargo test`（`run_vba_prints_what_excel_prints`）が Excel なしで同じ比較をします。`-Record` で Excel の出力に書き直します。`known.txt` の行（エントリーと行の番号）は既知の違いとして表示し、違いに数えません。
- `lo/`: LibreOffice の VBA 互換テスト（`basic/qa/vba_tests/*.vb`。VBA の関数ごとに `doUnitTest()` が、すべて合えば `"OK"` を返す）を、Excel 2021 と `ras run --vba` で動かして比べます（`Check-LibreOffice.ps1`）。テストは MPL-2.0 なので、このリポジトリには入れず、決まったコミットのものを `out\lo` に取ってきます。Excel が知らない `Option VBASupport 1` を除き、引数を括弧で囲んだ Sub の呼び出しに `Call` を付け、Shift_JIS にできない文字は文字列では `ChrW(…)`、コメントでは `?` にして、モジュール名を `LoAbs` のようにし、すべてを Excel が作った 1 つのブックに入れます。Excel でコンパイルできないモジュール（LibreOffice だけの書き方）は `ras excel compile` で見つけて除き、`MsgBox` を出すテストは動かしません。結果は、両方で `"OK"`、Excel でも `"OK"` でなく RAS も Excel と同じ結果（LibreOffice の期待が Excel と違うもの）、Excel と違うもの、の 3 つに分けて示します（`out\lo\results.json`）。`-ReuseExcel` で Excel の結果を使い回し、RAS だけを動かします。
- `events/`: イベントの順序。Excel はイベントを VBA に対して起こすので、こちらは `ras pack` したブックを Excel でマクロとして実行して比べます（関数が返す文字列を `Application.Run` で受け取ります）。生成した VBA がコンパイル エラーになると、Excel が VBA エディターで止まり、スクリプトも止まります。

## 必要なものと実行

Windows とデスクトップ版の Excel、Node.js、`cargo build --release` 済みの `target\release`（`ras.exe`・`ras_com.dll`・`ras_book.dll`）、「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」。

```bat
pwsh -File tools\standin-check\Check-StandIn.ps1
pwsh -File tools\standin-check\Check-StandIn.ps1 -Only clipboard,probe -KeepExcel
pwsh -File tools\standin-check\Check-StandIn.ps1 -Only vba -Record
```

結果は `out\results.json` と、`out\standin\<シナリオ>\Book.xlsx`・`out\excel\<シナリオ>.xlsx`。違いがあると終了コード 1 です。

## 見方の注意

- `failing` の 1 行目（手書き VBA の実行）と `regex` の最後（`ADODB.Connection`）は、互換レイヤーでは使えないものなので必ず違います。
- `manual` のブックの `F1` は、スクリプトが Excel の計算方法を自動に戻してから保存するために違います。
- `sheets` の 3 行目と `probe` の `added.codeName`: VBE で開いたことのないブックに追加したシートの `CodeName` は、Excel では空文字列です。
- `files` の最後: COM 経由のデバッグ実行では、閉じていない `TextStream` が残っていてフォルダーを削除できません（エラー 70。VBA では起きません）。
- `dictionary` の `Empty` / `Nothing`、`probe` の `missing` と `leadingZero`: ランタイムが `Empty` と `Nothing`、セルの数値の型を区別しないためです（README の「検証状況」）。
- `probe` の `interior.themeColor` と `date2`（列幅に収まらない日付の `#######`）は、互換レイヤーが対応していないものです。
- `shapes.deleteColumns` の `Comment 7` の幅と、`shapes.cells` の `Comment 6`（行全体・列全体でないセルの挿入）: メモの枠を Excel がどう動かすかの規則が分からなかったものです。

Excel を強制終了すると、開いていたブックが Excel の「使用できないアイテム」に入り、次から開けなくなります（`HKCU\Software\Microsoft\Office\16.0\Excel\Resiliency\DisabledItems`）。止まったときは、Excel のダイアログに答えて終わらせてください。
