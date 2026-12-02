# 変更履歴

リリースごとの変更です。各リリースのファイルは [Releases](https://github.com/cool0707/ras/releases) からダウンロードできます。

## 0.2.0

不具合の修正と、Excel での実行・テスト・ブックのツールの追加です。言語仕様: [docs/RAS_Language_Specification.md](https://github.com/cool0707/ras/blob/v0.2.0/docs/RAS_Language_Specification.md)

### 不具合の修正

- `path.join` と配列の `join` が同じ VBA の名前（`RAS_Join`）になり、Excel でコンパイル エラーになるのを直した（`path` の関数の VBA の名前に `Path` を付ける）
- アロー関数の中の配列を型付き配列の引数に渡すと、VBA のコンパイル エラーになるのを直した。`local` を予約語にした
- 2 次元配列の行ごとのメソッド（`map`・`filter`・`forEach` など）と、配列を返す `map` が VBA でも動くようにした
- 行・列の挿入で、移動するがサイズは変えない図形が大きくなるのを直した
- Excel での実行・比較、`ras test --excel`、スナップショット、`ras book samples` と、チェッカーの移植で見つかった不具合を直した

### 言語・検査

- 生成した VBA を 32bit・64bit の条件で検査し、VBE がコンパイルできないものをコンパイラの不具合（`E0904`）として報告する
- 警告を追加: セルの値を確かめずに `cInt` / `cLng` / `cDate` などで変換する箇所と暗黙の変換（`W0315`）、シートの名前の部分一致（`W0316`）、`lookAt` のない `Range.find`（`W0317`）
- RAS 上の実行で VBA と結果が変わりうる箇所（日付の表記、数値のユニオン型の `typeof`、`long`・`currency`・`decimal` の計算）を知らせる（`I0520`）
- `ras check --target stand-in` で、書式・図形・コントロール・ファイル ダイアログのメンバーと、引数の値によって使えない操作も警告する（`W0513`・`W0514`）
- 診断に関連する位置（二重の宣言の最初の宣言など）を付ける（JSON の `related`、言語サーバーの `relatedInformation`）
- ユーザーフォームの検査の結果も `--message-format json` で出す

### コマンド

- `ras excel run` / `compile` / `compare`: ブックのコピーにプロジェクトを書き込み、起動した Excel で関数を実行する・VBA をコンパイルする・元のマクロのブックと実行結果を比べる（Windows のみ）
- `ras run --arg` で引数のある関数・`@udf` を呼び、`--event` で利用者の操作を行い `@on` のハンドラを動かす
- `ras doc <名前>`: 型定義の API と互換レイヤーの対応状況を表示する（`--stand-in` で一覧）
- `ras book new`: CSV・JSON から、プロジェクトのブックのシート構成に合わせたブックを作る
- `ras book samples`: レシピに従って元のブックを書き換え、テストの入力のブックを作る（`--check` で確かめる）
- `ras book dump` / `diff` に `--styles`（フォント・塗りつぶし・罫線）を追加。`diff` は行・列の挿入・削除を対応付ける
- ブックの編集を速くした（大きなブックで約 3 倍）

### テスト

- `toMatchSnapshot` と `ras test -u`（`--update-snapshots`）
- `simulate(...)` で利用者の操作を行い、`@on` のハンドラを動かす
- 失敗したテストの結果に、テストの初めからのセルの差分を表示する（`--excel` でも）
- `ras test --excel`: テストから呼ぶプロジェクトの関数を、Excel の中で VBA として実行する（`[test] excel-calls`。大きく速くなる）
- 互換レイヤーではテストファイルを並行して実行する（`--sequence` で 1 つずつ）
- VS Code: 失敗したテストのブックをテスト エクスプローラーからシートプレビューで開ける

### Excel 互換レイヤー・シートビュー

- 図形の位置・大きさ（アンカー）、線（`Shape.Line`）・反転・コネクタ、メモ（コメント）を再現する
- シートビュー: 線（コネクタ）の端を両端のハンドルで動かす
- ProgressBar の既定の色を `highlight`、下地を `#D7D7D7` にした

## 0.1.0

最初のリリースです。

- `ras`（CLI）: Windows x64 / arm64、Linux x64、macOS arm64
- VS Code 拡張（`.vsix`）
- 言語仕様: [docs/RAS_Language_Specification.md](https://github.com/cool0707/ras/blob/v0.1.0/docs/RAS_Language_Specification.md)
