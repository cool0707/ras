# 変更履歴

リリースごとの変更です。各リリースのファイルは [Releases](https://github.com/cool0707/ras/releases) からダウンロードできます。

## 未リリース

### RAS on web

- ほかのブックへのハイパーリンクを、別のタブで開いてリンク先のセルを選ぶ。ページが持っていないファイルは、開く許可をダイアログで求める
- ハイパーリンクやデスクトップからブックを開くとき、読み込みが終わるまでホーム画面を表示せず、開いている途中の表示だけを出す
- 選んだブックをマクロが開いたまま終わったら、そのブックを別のタブで開く。すでに開いているタブがあれば前に出す
- 選んだブックを別のタブや Excel で直してからマクロをもう一度実行したとき、直す前の内容で動いていたのを直した
- マクロの `ThisWorkbook.Save` は、上書きできないときにダウンロードせず、未保存のままにして知らせる
- まだ読み込んでいないシートへ移動すると A1 が選ばれていたのを直した
- トリミングした画像を、画像全体を縮めて表示していたのを直した。画像のトリミングを加えた（図形の書式・右クリックの「トリミング」。`ras book edit` は `object` の `crop`）

## 0.4.0

Excel の無いブラウザーでマクロ付きのブックを開いて動かす RAS on web と、RAS のソースを持たないブックの VBA を変換して動かす機能を加え、Excel 互換レイヤーのブックと計算を spreadsheet-core に一本化して大きなブックを速くしたリリースです。言語仕様: [docs/RAS_Language_Specification.md](https://github.com/cool0707/ras/blob/v0.4.0/docs/RAS_Language_Specification.md)

### 不具合の修正

- Excel でコンパイル・実行できない VBA を出していたのを直した: `line` を予約された名前にした（`line_`）、宣言と手続きを両方持つ `vba` ブロックを最初の手続きの前で分ける（手続きの後ろの `Declare` を出さない）、Excel の `Constants` 列挙を `Long` で宣言する、Excel・Office・VBA の型や VBA の関数と同じ名前の標準モジュールに `_` を付ける
- シートプレビューの罫線・改ページ・セル内改行・図形の文字を Excel に合わせ、グリッドの罫線を目盛り線の上に描き、はみ出した文字の下には描かない。「はみ出す文字を表示しない」図形の文字が消えるのを直した
- `ras pack --web` が書かなかったドキュメント モジュール（`ThisWorkbook`・シート）と RAS のフォームを、手書きの VBA と誤って知らせていたのを直した
- `ras unpack --web` の `ras.toml` の `workbook` を、取り出したフォルダーからの相対パスにした

### RAS on web

- `ras pack --web` で RAS のソースをブックに埋め込み、Excel の無いパソコン・タブレットのブラウザーでブックを開いてマクロを動かす（§14.9.7、§14.10.11）。編集・リボン・キー操作・ファイルの保存・印刷・PWA、タイトルバーと Excel 風のホーム画面
- RAS on web の［コード］（Alt+F11）: 埋め込まれたソースを、プレイグラウンドのエディターで編集する。ブックの左に並べるか、別のタブで開くかを切り替えられる。［実行］（F5）・［マクロを再起動］で編集したソースを動かし、［保存］で VBA に変換してブックに書き込む。VBA を変換したソースは読み取り専用で、フォームはデザイナーで表示する。マクロが VBA のブックでは、［VBA］で VBA のプロジェクトを表示して編集でき、編集すると RAS に変換し直して（下の［RAS］に表示）そのまま実行でき、保存すると VBA をブックに書き込む（§14.10.11）。VBA のブックは開いたときに確かめずに RAS に変換し、通知バーに「RAS に変換して動かします」と出す
- 2 つのブックの比較（ファイル > ほかのブックと比較…）。VS Code の「ブックを比較」と `ras book diff` も同じ比較を使う（下）
- ユーザーフォームをタイトル バーで動かせる。フォームを表示している間も、ボタンのコードが変えたシートをすぐ描き直す
- Excel の Interactive canvas（chartEx の `cx:dashboard`）を、ネットワークを遮断した iframe で表示する。チャートシートはチャートシートのまま保存する
- プログラムのパスを Excel と同じ Windows のパスで扱い、ユーザーのフォルダーと別の Excel のブックを開く
- 大きなブックを速く開き・描き・編集する: 先に見える行から描く、必要な部分だけ描き直す、ファイル全体を読み直さずに編集する（グループ化・条件付き書式・グラフ・テーブルなども）、マクロをその場で有効にする、多くの数式の再計算で見えている所から先に出す。LibreOffice・ibisOffice との速さの比較（`docs/performance-comparison.md`）

### VBA の変換と実行

- `ras run --vba <ブック>` と RAS on web の［VBA を変換する］: RAS のソースを持たないブックの VBA を変換して、Excel なしで動かす（試験的。変換できない文は、その文だけが実行時エラーになる。§14.10.12）
- VBA の変換: 前のラベルへ飛ぶ `GoTo` を繰り返しに、繰り返しの最後のラベルへ飛ぶ `GoTo` を `continue` に、`Resume <ラベル>` で後始末に戻るエラー処理を `try` / `catch` にする。`Debug.Print a; b`、日付リテラル、`Stop`、`TypeOf … Is`、`x!Name`、`LSet` / `RSet`、`Option Base 1`、標準モジュールの大きさを指定した配列を変換する。`Exit Sub` の無い `On Error GoTo`（ラベルの後ろがエラーの無いときにも動く形）で、ラベルの後ろの文が `catch` の中にだけ入っていた誤りを直した
- `ras run --vba` / ［VBA を変換する］: ブロックに書けない流れ（ブロックの中へ飛ぶ `GoTo`、`GoSub` / `Return`、`On … GoTo`、`Resume` / `Resume Next`、任意の位置の `On Error`）を状態機械にして動かす。条件付きコンパイルは 64 ビットの Windows 版 Excel として決める（§14.10.12）
- `ras run --vba` を Excel と突き合わせる仕組み（`tools/standin-check/vba`、`Check-StandIn.ps1 -Only vba`）と、その期待値と比べるテスト。見つかった違いを直した: `Resume`・ハンドラからの `Exit Sub`・`On Error` で `Err` が消えるようにした、`Option Base 1` の `Array(…)` を 1 始まりにした
- JavaScript での実行で、`catch` で捕まえたエラーと `catch { resume; }` の中で失敗した文のエラーを `err.number` / `err.description` が返すようにした
- JavaScript での実行で、型のある配列への `redim`（`ReDim a(1 To n)`）が VBA と同じ添字の範囲と初期値を持つようにした
- `ras run --vba`: ローカル変数だけが持つオブジェクトの `Class_Terminate` を、VBA と同じところ（`Set x = Nothing`・別の `New` の代入・手続きの終わり・`With New` の `End With`）で呼ぶ
- Excel と、実際のブックと、LibreOffice のテストで、ブックの VBA を Excel と同じに動かすことを確かめた

### Excel 互換レイヤー

- ブックと計算を spreadsheet-core（umya-spreadsheet のフォークと計算エンジン）に一本化した。Excel 2021 で確かめた数式・範囲のハイパーリンク・表示フォントでの列幅と行の高さ。検索・条件の関数、共有数式、動く範囲をコピーせずに読む
- LibreOffice・ONLYOFFICE・ibisOffice の数式のテストを動かす仕組み（`tools/compat-tests`、`docs/compatibility-tests.md`）と、見つかった Excel との違いを直した（日本語の Excel の日付・和暦など）
- 互換レイヤーが変えた図形・コントロール（グループ・ActiveX の表示と値）をブックに保存し、実行中の表示にも出す
- 循環参照を Excel と同じに知らせる（ステータス バーと `Worksheet.CircularReference`）。`Application.Iteration` をブックに残す
- ふりがな（Excel 2021 の保存のしかた）と `Phonetics`・`Phonetic`・`SetPhonetic`・`GetPhonetic`、`PHONETIC` 関数
- ピボットテーブル（作成・新しいシートへの作成・フィールドの配置・更新のタイミング）
- セルの数式から `@udf` の関数を呼ぶ
- `Workbook.IsAddin`、`Workbook.FileFormat` を拡張子で返す

### シートプレビュー・`ras book edit`

（多くは RAS on web と互換レイヤーにも入れた）

- 大きなブックをその場で編集する（入力・書式・貼り付け・サイズ・行と列とシートの全体）。マクロの実行中の編集もその場で行い、編集を記録して `ras book replay` で再生する
- 数式バー: 角丸、複数行の表示、カッコの色分けと対応の強調、引数と戻り値を表示するデバッグ、関数の説明。読めない数式は入力した内容のまま編集に戻る。条件付き書式・入力規則・名前の定義でも同じ数式の入力欄を使う
- 図形とグラフのメニューを Excel に合わせ、図形を増やした。フリーフォーム（ペンでの描画・頂点の編集・頂点の種類・スナップ・頂点の整列）、オブジェクトの選択と表示（Selection Pane）、サイズ変更中も実際の形で描く
- シートの設定とページ設定を右のペインに、グラデーションの分岐点のドラッグ
- 選択範囲の網掛け、固定したウィンドウ枠の上の図形を動かさない、どのズームでも線の幅を保つ、ズームのダイアログ
- ピボットテーブル（フィールドの一覧・空のときの案内・新しいシートへの作成）、ふりがなの表示・編集・設定、スレッド形式のコメントのメンション
- 図形の文字の切り方と収め方を Excel 2021 に合わせた
- エラーとお知らせのバーをリボンの下に出し、対象のセルを示して自動で閉じる
- リボンと作業ウィンドウのアイコンを Material Symbols に倣った 1px の線にした
- 2 つのブックの比較: 行と列の挿入・削除を対応付け、GitHub のような行の差分、`ras book diff --format csv | markdown | html` と書き出し

## 0.3.0

シートプレビュー・`ras book edit`・Excel 互換レイヤーに Excel の機能を大きく足し、VBA の取り込みとリボン・プロジェクトの間の共有を加えたリリースです。言語仕様: [docs/RAS_Language_Specification.md](https://github.com/cool0707/ras/blob/v0.3.0/docs/RAS_Language_Specification.md)

### 不具合の修正

- 日本語の名前で始まる行でのパニック、`lastIndexOf` の位置、`Friend` の手続きの 64KB の検査、`--watch` の監視対象などを直した
- `Map` の `keys()`・`values()` を `for...of` で回す VBA の制御変数を常に `Variant` にした
- 型が `any` の値のメソッド呼び出しの名前付き引数を、JavaScript での実行でも名前で渡す
- 既定の行の高さの無いシートを保存すると行が低く描かれるのを直した
- 外部リンクの数式の表示とリンクのパスを、Linux・macOS でも正しい区切りにした
- ドリフトの判定で、省略した引数のカンマの間に VBE が入れる空白を無視する
- `ras test` が止められても、起動した Excel と Node を残さない
- シートに置く ActiveX と、フォーム・フレーム・コントロールの既定のフォントを Yu Gothic UI 10pt にした

### 言語・検査

- 2 次元配列の行の取り出し・`push` と、VBA の 64KB の上限の事前検出
- 呼び出し元がエラーを受け取る `RAS_ErrorDialogs`・`RAS_LastError`（§12.4.1）
- 型定義で `object` だったメンバー（`Range.Areas`・`Worksheet.HPageBreaks`・`Tab`・`DisplayFormat` など）に型を付け、互換レイヤーの検査の対象にした
- 組み込みのメンバーと関数を 1 つの表にし、検査と補完が同じ表を読む

### VBA・Excel との連携

- VBA の取り込み、`vba/` の書き戻しと `ras sync --pull`、`ras setup`、`ras pack --via-excel`
- `ras typegen`: タイプライブラリから型定義を作る（`@progId`）
- リボン（`ribbon.xml` と `@ribbon` のコールバック、`ribbonUI()`）
- プロジェクトの間で共有するモジュール（`ras.toml` の `[[shared]]`）
- `ras project rename`（プロジェクトの名前の変更）、`ras book grep`（全シートの検索）
- `ras excel` のエラーの受け取り・ダイアログの応答・Excel の起動を直した

### テスト

- `ras test --excel`: テストファイルをファイルごと VBA にして Excel の中で実行する
- 失敗の差分の表示を直した

### Excel 互換レイヤー

- 別の Excel（`CreateObject("Excel.Application")`）・`GetObject`・オブジェクトの受け渡し、`Application.OnTime`（実行モードも）
- 図形の追加・テーブル（`ListObjects`）・入力規則・条件付き書式、フィル・置換・文字の書式、重複の削除・フィルター オプション
- ウィンドウ・ダイアログの応答、外部リンクの解除・変更・更新、シートの配列のコピー・移動、別のブックへのシートのコピーとコピーしたシートのイベント
- 互換レイヤーが作るオブジェクトのメンバーも検査する

### シートプレビュー・`ras book edit`

（多くは互換レイヤーにも入れた）

- 行と列のグループ化・アウトライン、グラフの挿入と変更、区切り位置
- 印刷・ページ レイアウト表示（セルの直接編集も）・ページ設定（簡易印刷・コメントとエラーの印刷・先頭ページと奇数偶数で別のヘッダー/フッター・ヘッダーの画像まで）、改ページ プレビューでの区切りのドラッグ
- ブックの保護、スレッド形式のコメント（Microsoft 365 の Excel に揃えた表示）
- 色・アイコンでの絞り込みと並べ替え、テーブルの見出しのフィルター ボタン、テーブルの自動拡張・集計列・構造化参照の入力
- 表示の保存・印刷範囲・改ページ プレビュー、固定していない分割の保存
- `fit` と `Range.AutoFit` で行の高さ・列の幅を自動調整する
- 図形の複製、文字と位置で図形を選ぶ。`ras book dump` / `diff` にリンク・図形を追加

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
