# ロードマップ

Mac・Linux・Excel の無い Windows で、RAS と VS Code だけでマクロを開発するのに足りないものを、機能の分類ごとに並べます。このファイルには**残っている作業だけ**を書きます。

| 知りたいこと | 場所 |
|---|---|
| 実装されているもの・仕様との違い・検証した環境 | [実装状況と検証](site/guide/status.md) |
| リリースごとの変更 | [CHANGELOG](../CHANGELOG.md) |
| シートプレビュー・`ras book edit`・Excel 互換レイヤーでできる操作の対応 | [ブックの操作の対応表](book-operations.md) |
| 互換レイヤーのメンバーごとの対応 | [Excel 互換レイヤーの対応状況](standin-members.md) |

仕様の節番号は [RAS_Language_Specification.md](RAS_Language_Specification.md) のもの。`#` は項目の番号で、コミットやほかのドキュメントから「ROADMAP の 16」のように参照するため、実装が済んでも付け替えません。

| 優先度 | 意味 |
|---|---|
| P0 | Excel の無い環境で「書く → 動かす → 確かめる」を回すのに欠かせないもの（すべて実装済み） |
| P1 | 無いと手戻りや推測が多くなるもの |
| P2 | 開発体験を大きく良くするもの |
| P3 | あると便利なもの・残っている仕様の実装 |

同じ優先度の中では、表の上にあるものから着手します。

## 言語・コンパイラ

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 32 | P3 | 予約語との衝突を減らす（`local`・`inline`・`resume`・`write`） | 自然な名前とぶつかる |

仕様のうち一部だけ実装している節（§6 リンター、§8 最適化、§11 `declare`、§13 VBA の罠の回避）の残りは、[実装状況](site/guide/status.md#言語コンパイラ) の補足にあります。

## テスト・Excel での実行

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 16・21 | P3 | VBA で実行するテストファイルで `mock*`・`printed`・`toMatchSnapshot`・`useWorkbook`・`simulate` を使えるようにする | 今はこれらを使うファイルを、ファイルごと JavaScript から COM で実行する（遅く、`ras pack` と同じ VBA を通らない）。`mock*` には、生成する VBA の呼び出しを差し替え可能にする必要がある |
| 10 | P3 | Windows の Excel への橋渡し（`ras agent`） | Mac・Linux で作ったものを本物の Excel で確かめる。Windows の機械に常駐させ、ネットワーク越しに同期・マクロの実行・`ras test --excel`・結果のブックの取得を行う。self-hosted runner の CI の例は [テスト](site/guide/test.md) に書いた。見送り: 1 台の Excel を複数人で使う無人の自動操作は、Microsoft がサポートしておらず、ライセンスも使う人ごとに要る。1 対 1 ならその Windows で開発すればよい |

16 で調べて採らなかったもの: Excel を非表示にすると COM の呼び出しが 2〜4 倍速いが、`Worksheet.Activate` の違い（§14.12.7）のため表示したままにした（今は画面の外に置く。最小化すると `Validation.Add` が 1004 になるため。44）。`ScreenUpdating = False` と、`IEnumVARIANT::Next` でのまとめ取りは効果が無かった。

## Excel との同期・ユーザーフォーム

| # | 優先度 | 作業 | メモ |
|---|---|---|---|

ライブ同期（§14.1〜14.8）とユーザーフォーム（§14.11）の細かい残りは、[実装状況](site/guide/status.md#excel-との連携同期書き込みユーザーフォームexcel-での実行) の補足にあります。

## Excel 互換レイヤー

| # | 優先度 | 作業 | メモ |
|---|---|---|---|

今は残っている作業はありません。シートプレビュー・`ras book edit` にあって互換レイヤーに無い操作は、下の「3 つの入口を揃える」にあります。Excel と違う結果になる既知の点は [検証状況](site/guide/status.md#検証状況) にあります。

## シートプレビュー・ブックのツール

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 7 | P3 | Excel で開いているブックの編集 | 今はエラーにする |
| 7 | P3 | シートプレビューに無い Excel の機能 | ブックの共有（レガシの共有ブックと変更履歴）、スレッド形式のコメントの Microsoft 365 での確認（この PC の Excel 2021 はスレッドを扱えない）とメンション（@） |
| 7 | P3 | シートプレビューの操作の細かい残り | 数式の入力中にほかのシートのセルをクリックして参照を入れる、Shift+ドラッグでの挿入、アイコンを 1 つずつ選んだアイコン セット、図形のグラデーション・線の種類・ぼかしと 3-D・文字の書式 |
| 7 | P3 | 図形の文字のはみ出しの Excel での確認 | 「はみ出す文字を表示しない」で文字を切る範囲を、図形の四角から内部の余白（既定で上下 3.6pt・左右 7.2pt）を引いた範囲にした。Excel が余白を引かず図形の四角そのもので切るのかを確かめる。合わせて、「テキストに合わせて図形のサイズを調整する」の高さが角丸四角形・扇形などで Excel と同じか（今は形の内側の文字の枠を考えずに、文字の高さと余白だけで決める） |

ファイルの書き換えでは行わないもの（Excel で行う）: テーブルの列をまたぐ列の挿入・削除、ピボットテーブルのあるシートでの挿入・削除。`ras book view` が作るブラウザー用の HTML は読み取り専用です。

## 3 つの入口を揃える

シートプレビュー（人間）・`ras book edit`（AI・スクリプト）・Excel 互換レイヤー（RAS のプログラム）は、同じブックを操作するのに、できることが揃っていません。操作ごとの対応と、揃っていないところの一覧は [ブックの操作の対応表](book-operations.md) にあります。シートプレビューと `ras book edit` は同じ編集（`Op`）を通るので、主な差は互換レイヤーと `ras book dump` にあります。

| # | 優先度 | 作業 | メモ |
|---|---|---|---|

今は揃える作業はありません（残りの差は [対応表](book-operations.md#揃っていないところ)）。新しい操作を足すときは、`Op` → シートプレビューの画面 → 互換レイヤーのメンバーの順に 3 つとも足し、対応表を更新します。

## RAS on web

`ras pack --web` で書き込んだブックを、ブラウザーで開いてマクロを動かすページ（§14.9.7・§14.10.11、[RAS on web](site/guide/web.md)）の残り。

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 67 | P1 | 行・列・セルの挿入と削除、並べ替え、フィルターを、開いたままのブックの上で行う | 今は編集のたびにブックのファイルを開いて書き、読み直して全シートを描き直す（60 万セルのブックをネイティブで計測: 挿入・削除は編集 5〜6 秒 + 描き直し 2〜3 秒、並べ替えは編集 30 秒）。セルの入力（項目の 63）と同じく、開いたままのブックに加えて触れたシートだけを描き直し、ファイルは保存のときに書く。元に戻すための記録（動いたセル・数式の参照・行と列）が要る。並べ替えの 30 秒は、読み書きとは別に遅い箇所がある |
| 68 | P2 | 残りの編集を、ブックのファイルを読み直さずに行う | テーブルの作成（60 万セルで 37 秒）・サイズ変更、条件付き書式、グループ化とアウトライン、区切り位置、重複の削除、フィルター オプション、標準の幅、列の幅の自動調整、グラフ、フォーム コントロールと ActiveX コントロールの追加（10 秒）、リンクするセルや値を変えるコントロールの編集、ウィンドウの分割、改ページのドラッグ、名前の変更（数式が追従する）、シートの追加・削除・移動・表示、ブックの保護、外部リンク。項目の 66 と同じ形（ファイルは部品だけ、開いたままのブックへ読み戻す）にできるものと、67 と同じくブックの上で行うものに分ける |
| 69 | P2 | マクロを有効にした後のシートの設定の編集、上限を超えるセルの編集 | 項目の 66 はマクロを有効にする前だけ。有効にした後は実行中の互換レイヤーの `Book` が正（項目の 61）で、ファイルと食い違う（マクロが入力規則や枠の固定を変えている）ため、ファイルから読み戻せない。互換レイヤーの `Book` に直接加える形にする。セルの編集は、貼り付け・フィル・結合・移動が 20,000 セルまで、行と列のサイズが一定の本数までを開いたままのブックで行い、超えるとファイルに戻る |
| 70 | P3 | ハイパーリンクのあるセルの列の幅 | ブックを読むと、ハイパーリンクのあるセルの列が、シートの標準の幅ではなく umya-spreadsheet が新しい列に付ける幅になる（72px の列が 67px）。項目の 66 のテストで見つけた。読むときに、ファイルに `col` の無い列の幅を付けない |
| 64 | P3 | Excel の実機での確認 | 埋め込みが Excel 2021・Microsoft 365・Excel for the web での保存（上書き・名前を付けて・`.xlsb`）で残ること、`ras sync` での `CustomXMLParts` の書き込み |

## 開発の基盤

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 41 | P3 | VBA の構文解析をクレートに分ける | `ras-compiler/src/vba2ras/` は compiler の `analyze`・`model`・イベントの表を使い、compiler も `declarations`・`vba_name_of` を使うので、そのままでは別のクレートにできない。字句解析と構文解析（`lex.rs`・`ast.rs`・`parse.rs`）を依存の無いクレート（`ras-vba` など）に出し、`declarations` をその上に作り直してから、出力（`emit/`）を分けるか決める |
| — | P3 | 32bit Office・macOS での検証 | `RAS_Rebase` の 32bit 側のオフセット、macOS での `ras run`・`ras test` |

## 実装済みの項目

番号を引くための一覧です。内容は右の場所にあります。

| # | 機能 | 分類 | 場所 |
|---|---|---|---|
| 1 | テスト（`ras test`。`--excel`・スナップショット・並行実行・`simulate`） | テスト | §14.12、[テスト](site/guide/test.md) |
| 2 | CLI からの実行（`ras run`。`--arg`・`--event`） | CLI | §14.13、[Excel なしで動かす](site/guide/run.md) |
| 3 | ブックをテキストで見る・比べる（`ras book dump` / `diff`。`--styles`） | ブックのツール | §14.14、[ブックを見る・比べる](site/guide/book.md) |
| 4 | 機械可読の診断（`--message-format json`）とエラーの説明（`ras explain`） | CLI | §14.15 |
| 5 | 互換レイヤーで使えない API の事前警告（`ras check --target stand-in`）。互換レイヤーが作るオブジェクト（`Characters`・`Window`・`SortFields`・`ListRows`・`AutoFilter`・`FileDialogFilters` など）のメンバーと、互換レイヤーに無いオブジェクト（`Excel.Chart` など）の型の警告。型定義で `object` だったメンバー（`Range.areas`・`Worksheet.hPageBreaks`・`tab`・`displayFormat`・`Shape.controlFormat`・`Chart.chartTitle` など）の型を定めて、そのメンバーも検査する。別のブック・新しいブックへのシートのコピー・移動を互換レイヤーで実行（Excel 2021 で測ったとおり）。ほかのシートへの参照は外部参照（リンクのパートと値）にし、`Sheets(Array(...)).Copy` / `Move` / `Delete`、同じブックでコピーしたシートのモジュールのイベント（`this` とモジュールの変数はコピーのもの）も。Excel 2021 で確認（2026-12-07） | 互換レイヤー | §14.15、§14.10.8 |
| 6 | ダイアログ・外部呼び出しの置き換え（`ras run` のオプション、`launch.json` の `answers`） | 実行 | §14.13、[Excel なしで動かす](site/guide/run.md) |
| 7 | シートの表示と編集（シートプレビュー、`ras book view` / `edit`）。すべての編集を Excel で開いて確認（残りは上） | シートプレビュー | §14.14、[ブックを編集する](site/guide/book-edit.md) |
| 8 | AI 向けの短いドキュメント（`AGENTS.md`・[早見表](cheatsheet.md)・`llms.txt`） | CLI | [AI エージェントと使う](site/guide/ai.md) |
| 9 | 生成 VBA の構文検査（32bit / 64bit、`E0904`） | コンパイラ | §13.8 |
| 10 | Windows と Excel のある self-hosted runner での CI の例（`ras agent` は上） | テスト | [テスト](site/guide/test.md) |
| 11 | 互換レイヤーと Excel の突き合わせ（`tools/standin-check`）と対応状況の一覧（`ras doc --stand-in`） | 互換レイヤー | [検証状況](site/guide/status.md#検証状況)、[対応状況](standin-members.md) |
| 12 | API・型定義を CLI で引く（`ras doc`） | CLI | §14.15 |
| 13 | ロケール・数値精度の違いの警告（`I0520`） | コンパイラ | §14.10.5 |
| 14 | 入力用ブックの生成（`ras book new`・`ras book samples`） | ブックのツール | §14.14、[ブックを見る・比べる](site/guide/book.md) |
| 15 | リボン（`ribbon.xml` と `@ribbon` のコールバック、`ribbonUI()`） | 言語・CLI | §12.5、[シートとブックのコード](site/guide/sheets.md) |
| 15 | `ras typegen`（タイプ ライブラリの読み取り。Windows 以外でも動く）と `@progId` | CLI | §15.3、[プロジェクトの構成](site/guide/project.md) |
| 15 | ユーザーフォームのデバッグ実行のキー入力・マウスのボタンのイベント、`ControlSource` | 互換レイヤー・ユーザーフォーム | §14.10.7 |
| 15 | `vba/` の標準・クラスモジュールのブックへの書き戻し（`pull-unmanaged = false`）と `ras sync --pull`（変わった側を基準と比べて決める） | CLI | §14.7.5、[同期](site/guide/sync.md) |
| 15 | `vba:` インポート（`vba/` の標準モジュールの公開の名前を型付きで呼ぶ） | 言語 | §14.7.6 |
| 15 | `ras setup`（`AccessVBOM` の設定）と `ras pack --via-excel`（画面に表示しない Excel 経由の書き込み）。Excel 2021 で確認（2026-12-06） | CLI | §14.9.5、§14.9.6 |
| 16 | テストを VBA にして Excel の中で実行する（残りは上） | テスト | §14.12.7 |
| 17 | 落ちやすい変換の警告（`W0315`） | コンパイラ | §2.6.6 |
| 18 | シートの名前・見出しの部分一致の警告（`W0316`・`W0317`） | コンパイラ | §13.4 |
| 19 | 互換レイヤーの図形・コントロールの位置とメモ（`Placement`、セルの挿入・削除での移動。`tools/standin-check` で Excel と突き合わせ） | 互換レイヤー | §14.10.8 |
| 20 | gridcraft-core の修正（wasm32 での `js-sys`、午前・午後の読み取り）を xljs に戻し、`vendor/gridcraft-core` と `Cargo.toml` の `[patch]` を外した | 開発の基盤 | `crates/ras-workbook/Cargo.toml` |
| 21 | `ras test --excel` で `ras pack` と同じ VBA を通す、JavaScript で実行したファイルと理由の表示 | テスト | §14.12.7 |
| 22 | 非対話のエラー（`RAS_ErrorDialogs`・`RAS_LastError`） | 言語 | §12.4.1 |
| 22 | `ras excel run` / `compare` がマクロ入口・イベントのエラーを `RAS_LastError` で受け取る（ダイアログを出さない） | テスト | §14.17 |
| 23 | 中断された `ras test --excel` の Excel の後片付け | テスト | §14.12.7 |
| 24 | プロジェクトの間で共有するモジュール（`ras.toml` の `[[shared]]`） | CLI | §15.2.1、[プロジェクトの構成](site/guide/project.md) |
| 25 | 互換レイヤーのウィンドウの情報（`Window`・外部リンク・テーブルのフィルターの `FilterMode`）。外部リンクの解除・変更・更新（`BreakLink`・`ChangeLink`・`UpdateLink`・`LinkInfo`、ほかのブックを参照する数式を残して保存する）と固定していない分割の保存（`Split`・`SplitRow`・`SplitVertical` など）を、`ras book edit` の `externalLink`・`split` とシートプレビューの「リンクの編集」・「分割」にも。Excel 2021 で確認（2026-12-06） | 互換レイヤー・ブックのツール | §14.10.8、§14.14 |
| 26 | 互換レイヤーの別の Excel（`CreateObject("Excel.Application")`）・`Application.OnTime`・`Application.Run` でプロジェクトの関数を呼ぶ。`GetObject`（動いている Excel・開いているブック・閉じたブックを隠して開く）、別の Excel へのこの Excel のオブジェクトの受け渡し（呼び出し中に呼び返す）、別の Excel のフォーム・`MsgBox` などを起動したプログラムの表示先・応答で扱う、シートプレビューの実行モード（VS Code・プレイグラウンド）での `OnTime`。Excel 2021 で測った。別の Excel のモーダルなフォームへの応答と、実行モードの `OnTime` の描き直しは実機の VS Code（Windows）で確認（2026-12-06） | 互換レイヤー | §14.10.8 |
| 27 | `ras book edit` / `ras book samples` の図形の複製（`duplicate`）、文字・位置で図形を選ぶ（`find`） | ブックのツール | §14.14、[ブックを編集する](site/guide/book-edit.md) |
| 33 | ブックの全シートの検索（`ras book grep`）、プロジェクトの名前の変更（`ras project rename`） | CLI・ブックのツール | §7.3、§14.14、[ブックを見る・比べる](site/guide/book.md) |
| 34 | 互換レイヤーで図形・画像・コントロールを追加する（`Shapes.AddShape` / `AddTextbox` / `AddLine` / `AddPicture` / `AddFormControl`、`OLEObjects.Add`）、回転・重なり順（実行中だけ。保存は上の対応表） | 互換レイヤー | §14.10.8 |
| 35 | 互換レイヤーのテーブル（`ListObjects`。読み取り）・入力規則（`Range.Validation`）・条件付き書式（`Range.FormatConditions`） | 互換レイヤー | §14.10.8 |
| 36 | `ras book dump` / `diff` にハイパーリンク・図形とコントロール・表示・シートの保護・外部リンクを出す | ブックのツール | §14.14、[ブックを見る・比べる](site/guide/book.md) |
| 37 | 互換レイヤーの `Range.AutoFill`・`FillUp` / `FillLeft`・`Replace`・`Characters` | 互換レイヤー | §14.10.8 |
| 39 | CLI の入口の使い分け（`ras book edit` / `ras sheet` のヘルプ、[ブックを編集する](site/guide/book-edit.md#どれを使うか)、プロジェクトのブックへの `--op sheet` の警告）。`ras book edit` の `fit` の `range` と互換レイヤーの `Range.AutoFit` で、フォントの名前と大きさから見積もって行の高さ・列の幅を自動調整する（Excel 2021 と比べて、行の高さは同じ、列の幅は 1 文字ほどの差。2026-12-06） | `ras book edit`・互換レイヤー | §14.10.8、§14.14、[ブックを編集する](site/guide/book-edit.md) |
| 38 | シートプレビュー・`ras book edit` の重複の削除・フィルター オプション・表示の設定（倍率・目盛線・見出し・改ページ プレビュー）の保存・印刷範囲・改ページ、シートプレビューの改ページ プレビュー、互換レイヤーの `HPageBreaks` / `VPageBreaks`・`Range.PageBreak` | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 40 | 属性に書く文字列の改行・タブ（`&#10;`・`_x000A_`）と、Excel が書いた `_xHHHH_` の読み取り（入力規則のメッセージ・名前のコメント・ハイパーリンクのヒント） | ブックのツール・互換レイヤー | §14.14 |
| 42 | シート・ブック・フォームのメンバーやコントロールと同じ名前の標準モジュールを、そのモジュールから呼ぶ（修飾を付けずに書く。決まらなければ `E0644`） | コンパイラ | §13.6 |
| 43 | ジェネリック クラスの `instanceof` を JavaScript でも型引数で区別する | 互換レイヤー | §14.10.8 |
| 44 | `ras excel run` でモジュールと同じ名前の関数を呼ぶ、VBA プロジェクトにアクセスできないときに `ras setup` を案内する、最小化していた Excel を画面の外に置いて `Validation.Add` を通す | テスト | §14.17 |
| 45 | 入力規則・条件付き書式の互換レイヤーのエラーを Excel に揃える（入力時メッセージ 254 文字、`FormatConditions.Add` のエラー 449・5） | 互換レイヤー | §14.10.8 |
| 46 | `ras typegen` で Office のライブラリ（Word・PowerPoint）の型定義を作る、`ADODB` を同梱の `Stream` と重ならずに作る（既にある型・定数を省く） | CLI | §15.3 |
| 28 | 2 次元配列の行の取り出し（`m[i]`）・`for...of`・`push` | 言語 | §4.5 の「2 次元配列の行」 |
| 29 | VBA の 1 プロシージャ 64KB の上限の事前検出（`W0903`、インライン展開の打ち切り） | コンパイラ | §8.2、§13.8 |
| 30 | 互換レイヤーの残りの違い（`strConv`・`format` の日付・メモの枠と番号・`DisplayFormat`・図形の名前を VBA と同じ英語に） | 互換レイヤー | §14.10.8 |
| 31 | ダイアログを Excel で通しで確かめる（`answerDialog`、`ras run --dialog`、`ras excel run --dialog` / `--msgbox` / `--inputbox`） | テスト | §14.11.15、§14.17 |
| 31 | `ras excel run` の `Application.InputBox`・ファイルのダイアログ（`--open-file` / `--save-file`）への応答、`ras excel compare` の応答の指定、VBA にしたテストでクラスから出るエラー（`Dialog` のエラー 5 など）を `toThrow` で確かめる（起動した Excel だけ VBE のエラー トラップを変える） | テスト | §14.17、§14.11.15 |
| 47 | グループ化・アウトライン: シートプレビューのデータ → アウトライン（グループ化・グループ解除・詳細データの表示と非表示・クリア・設定）と、行番号の左・列見出しの上の線とボタン、`ras book edit` の `group` / `ungroup`・`outline`、互換レイヤーの `Range.Group` / `Ungroup` / `OutlineLevel` / `ShowDetail` / `ClearOutline`・`Worksheet.Outline`、`ras book dump` / `diff` のアウトライン。同じプログラムを Excel 2021 で実行した記録（88 行）と一致し、書き換えたブックは修復なしに開く（2026-12-06） | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 48 | グラフの挿入と変更: シートプレビューの挿入 → グラフ、図形の書式 → グラフ（種類の変更・データの選択・タイトル・凡例）、`ras book edit` の `chart`、互換レイヤーの `ChartObjects` / `Shapes.AddChart2` / `Chart`（`ChartType`・`SetSourceData`・`HasTitle`・`HasLegend`・`SeriesCollection`。保存する）、`ras book dump` / `diff` のグラフの種類・系列。集合縦棒・積み上げ・折れ線・円・ドーナツ・面・散布図・レーダーの 25 種類。Excel 2021 のリボンが書くグラフと同じ形で書き、25 種類とも修復なしに開いて同じ `ChartType`・系列になる。同じプログラムの記録（32 行）が Excel 2021 と一致（2026-12-06） | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 49 | 区切り位置: シートプレビューのデータ → 区切り位置（区切り文字か固定長、引用符、列のデータ形式、表示先、データのプレビュー。上書きは確認する）、`ras book edit` の `textToColumns`、互換レイヤーの `Range.TextToColumns`（省略した引数は前の呼び出しのまま。`FieldInfo` の形式）。切り分けた文字はセルに入力したときと同じに読み（数値・日付・数式）、Excel と同じく `Change` は起きない。合わせて、時刻だけの表示形式のセルの `Range.Value` を数値に、日付を入れたセルの `Range.Formula` を数値の文字列にした（Excel と同じ）。同じプログラムの記録（23 行と 3 行）が Excel 2021 と一致（2026-12-06） | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 50 | 印刷・ページ レイアウト表示・ページ設定: シートプレビューのページ レイアウト タブ（余白・印刷の向き・サイズ・印刷範囲・改ページ・印刷タイトル・拡大縮小印刷・枠線と見出しの印刷）、ページ設定ダイアログ（ページ・余白・ヘッダー/フッター・シート）、表示 → ページ レイアウト（シートを用紙ごとに表示。ヘッダーとフッターをクリックして編集）、印刷プレビュー（Ctrl+P）と印刷、`ras book edit` の `pageSetup`、互換レイヤーの `PageSetup`（保存する。Excel が受け付けない値はエラー 1004）と `Application.CentimetersToPoints` / `InchesToPoints`、`ras book dump` / `diff` のページ設定。印刷タイトルの行は、後ろのページの行数を減らす（Excel 2021 の改ページの位置と一致）。シートのコピーは、印刷範囲と印刷タイトルもコピーする。同じプログラムの記録（41 行）が Excel 2021 と一致し、`pageSetup` で書いたブックと互換レイヤーが保存したブックを Excel 2021 が修復なしに同じ設定で読む（2026-12-06） | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 51 | 改ページ プレビューでの区切りのドラッグ: シートプレビューの改ページ プレビューで、改ページの線（自動・手動）と印刷範囲の端をドラッグする。`ras book edit` の `pageBreak` の `move`、互換レイヤーの `HPageBreak.Location` / `VPageBreak.Location` の設定と `DragOff`。動かした改ページは手動になり、通り越した手動の改ページは消え、1 ページに収まらない位置へ動かすと拡大/縮小が小さくなる（印刷タイトルの分も数える。倍率が変わるときは、前のページの改ページを手動にして残す）。範囲の外へドラッグすると解除する。ページの計算をプリンターのドット（600 dpi）の単位にして、小さい倍率でも Excel と同じページになるようにした。シートを追加・移動したとき、シートの名前（印刷範囲・印刷タイトルと、シートの範囲の名前定義）がほかのシートのものになっていたのを直した。同じプログラムの記録（27 行）が Excel 2021 と一致（2026-12-06） | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 52 | ブックの保護（シート構成）: シートプレビューの校閲タブ（シートの保護・ブックの保護。保護している間は、シートの追加・削除・名前の変更・移動・コピー・非表示・再表示・見出しの色を Excel と同じメッセージで断る）、`ras book edit` の `protectWorkbook`、互換レイヤーの `Workbook.Protect` / `Unprotect` / `ProtectStructure` / `ProtectWindows`（保護している間は、シートを変える操作がエラー 1004。保護済みのブックへの `Protect` は Excel と同じく保護を解除する）、`ras book dump` / `diff` のブックの保護。パスワードは Excel と同じ SHA-512 のハッシュで書き、`workbookProtection` を Excel が書く位置（`bookViews` の直前）に置く。同じプログラムの記録（26 行）が Excel 2021 と一致し、`protectWorkbook` で保護したブックと互換レイヤーが保存したブックを Excel 2021 が修復なしに開いて、同じパスワードで解除できる（2026-12-06） | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 53 | スレッド形式のコメント: シートプレビューの校閲 → 新しいコメント（Ctrl+Shift+F2。コメント・返信・編集・解決・削除）、セルの紫の印とマウスを置いたときのスレッドの表示、`ras book edit` の `comment`、互換レイヤーの `Range.AddCommentThreaded` / `CommentThreaded` / `Worksheet.CommentsThreaded`（型定義も足す）、`ras book dump` / `diff` のコメント。Microsoft 365 が書く形（`xl/threadedComments/`・`xl/persons/person.xml` と、スレッドを扱えない Excel が代わりに表示するメモ）で書く。メモのあるセルにはコメントを、コメントのあるセルにはメモを付けない。Excel 2021（16.0 build 20326）は VBA からスレッド形式のコメントを使えない（`AddCommentThreaded` がエラー 1004）ため、互換レイヤーは Microsoft のドキュメントの仕様に合わせ、実機との突き合わせはしていない。Excel 2021 では、`comment` で書いたブックと互換レイヤーが保存したブックが修復なしに開き、コメントが「[スレッド化されたコメント]…」のメモとして表示され、保存し直してもスレッドのパートが残ることを確認した（2026-12-06） | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 54 | 色・アイコンでの絞り込み: シートプレビューの見出しの ▾ → 色フィルター（列のセルが表示している塗りつぶし・フォントの色・アイコンの一覧から選ぶ）、`ras book edit` の `filterBy` の `fillColor`（`#RRGGBB` / `none`）・`fontColor`（`#RRGGBB` / `auto`）・`icon`（`{set, index}` / `none`）、互換レイヤーの `Range.AutoFilter` の `xlFilterCellColor` / `xlFilterFontColor` / `xlFilterNoFill` / `xlFilterAutomaticFontColor` / `xlFilterIcon` / `xlFilterNoIcon` と `Workbook.IconSets`。Excel と同じく、条件付き書式が表示している色・アイコンで比べ、テーマの文字色のフォントは「自動」とみなす。Excel が書く形（`colorFilter` とスタイルの `dxf`、`iconFilter`）で保存し、ブックにある色・アイコンのフィルターも読む（今までは「不明なフィルター」として残すだけだった）。同じプログラムの記録（16 行）が Excel 2021 と一致し、`filterBy` で書いたブックと互換レイヤーが保存したブックを Excel 2021 が修復なしに開いて、同じ演算子・色として読み、再適用しても同じ行が残る（2026-12-06） | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 55 | 色・アイコンでの並べ替え: シートプレビューの見出しの ▾ → 色で並べ替え（列のセルが表示している塗りつぶし・フォントの色・アイコンから選ぶ）、右クリック → 選択したセルの色・フォントの色・アイコンを上に表示、並べ替えのダイアログの並べ替えのキー（セルの値・セルの色・フォントの色・条件付き書式のアイコン）と順序（上・下）、`ras book edit` の `sort` のキーの `fillColor`・`fontColor`・`icon`、互換レイヤーの `SortFields.Add` の `xlSortOnCellColor` / `xlSortOnFontColor` / `xlSortOnIcon` と `SortField.SortOnValue`・`SetIcon`・`SortOn`・`Order`・`Priority`・`Delete`・`ModifyKey`。Excel と同じく、条件付き書式が表示している色・アイコンで比べ、それを表示しているセルの行を上（下）に移してほかの行の順序を保つ。色を指定しないキーは塗りつぶしなし・自動の色・アイコンなしのセル。同じプログラムの記録（31 行）が Excel 2021 と一致（2026-12-07）。`W0514` はユーザー設定リスト（`customOrder`）と `xlSortTextAsNumbers` だけになった | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 56 | ページ レイアウト表示でのセルへの直接入力: 用紙ごとのページのセルに、標準の表示と同じく入力・編集できる（文字を打つ、ダブルクリック・F2 で編集、Enter・Tab・矢印で確定と移動、数式の入力中のクリックで参照を入れる、IME）。入力する欄を、ページの拡大縮小とズームのまま、そのページのセルの上に置く（印刷タイトルで繰り返す行は、最初のページのセル） | シートプレビュー | [ブックの編集](site/guide/book-edit.md) |
| 57 | ページ設定の残り: 簡易印刷・コメントとメモの印刷（シートの末尾・画面表示イメージ）・セルのエラーの印刷（<空白>・--・#N/A）・先頭ページと奇数/偶数ページで別のヘッダーとフッター・ヘッダーとフッターの画像・ドキュメントに合わせて拡大/縮小・ページ余白に合わせて配置。シートプレビューのページ設定ダイアログ（ヘッダー/フッターの偶数ページ・先頭ページの切り替えと「図…」、シートの簡易印刷・コメントとメモ・セルのエラー）、ページ レイアウト表示と印刷への反映（シートの末尾のメモは最後のページ）、`ras book edit` の `pageSetup` の `draft`・`printComments`・`printErrors`・`differentFirst`・`differentOddEven`・`firstHeader` など・`scaleWithDoc`・`alignWithMargins`・`pictures`、互換レイヤーの `PageSetup` の `Draft`・`PrintComments`・`PrintNotes`・`PrintErrors`・`FirstPage` / `EvenPage` / `OddPage`・`LeftHeaderPicture` などの `Graphic`、`ras book dump` / `diff`。Excel 2021 と同じ形で書き（`pageSetup` の属性、`headerFooter` の 6 つの子、画像は `legacyDrawingHF` の VML）、モデルに無い設定はブックを開くときに読んで保存のときに書く。同じプログラムの記録（34 行）が Excel 2021 と一致し、保存したブックを Excel 2021 が修復なしに同じ設定として読む（2026-12-07） | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 58 | テーブルのフィルター: シートプレビュー（プレイグラウンドを含む）のテーブルの見出しの ▾ が、シートのフィルターと同じメニュー（並べ替え・値の一覧・テキスト/数値/日付フィルター・トップテン・クリア）を開く（今までは描くだけで何も起きなかった）。`ras book edit` の `filterBy` の `table`、テーブルの部品の `autoFilter` に書く。色・アイコンでの絞り込みと、互換レイヤーの `ListObject` のフィルターは未対応 | シートプレビュー・`ras book edit` | [ブックの編集](site/guide/book-edit.md) |
| 59 | テーブルの自動拡張・集計列・構造化参照の入力: シートプレビュー（プレイグラウンドを含む）で、テーブルのすぐ下の行・すぐ右の列への入力でテーブルを広げる（Excel のオートコレクトの既定と同じ）、空の列（すぐ右の列を含む）への数式を列全体に入れる集計列、数式の入力中のクリックで構造化参照（`[@列]`・`テーブル[@列]`・`テーブル[列]`）。`ras book edit` の `tableResize`（集計列は新しい行に続く）。集計列の `calculatedColumnFormula` は書かない（Excel で開いた後の行の追加では続かない）。互換レイヤーの `ListObject.Resize`・`ListRows.Add` は未対応 | シートプレビュー・`ras book edit` | [ブックの編集](site/guide/book-edit.md) |
| 60 | コメントを Microsoft 365 の Excel の表示に揃える: シートプレビュー（プレイグラウンドを含む）で、コメントのあるセルを選ぶとセルの横にスレッドのカードをモーダレスで表示する（返信・解決/もう一度開く・編集・削除をその場で。Ctrl+Enter で投稿）。解決済みのスレッドにも返信できる（解決済みのまま）。校閲 → コメントの表示で、シートのすべてのコメントを右のウィンドウに表示する（クリックでセルを選択。ワークブックを編集できないページでも表示）。校閲 → 前のコメント・次のコメント | シートプレビュー | [ブックの編集](site/guide/book-edit.md) |
| 61 | 編集を 1 つのモードに（RAS on web）: マクロを有効にした後は、実行中の互換レイヤーの `Book` だけを正にし、ページの編集をすべてそこに加える（プログラムは止まらない）。セルへの入力は互換レイヤーで（`Change`）、それ以外の編集はファイルへの `patch::apply` と読み込み直し（`--serve` の `reload`。ブックとシートのオブジェクトは保つ）で、セルの内容を変えた範囲に `Change` を起こす。元に戻すはファイルの読み込み直しで、マクロがブックを変えると消える。スイッチはデザイン／実行（Excel のデザインモード）。保存と読み込み直しで、互換レイヤーが書き出さない図形・フォームコントロール・ActiveX コントロールをファイルから写す | RAS on web | §14.10.11、[RAS on web](site/guide/web.md) |
| 62 | 入口を Excel と揃える（RAS on web）: ブックのリボン（`customUI`）のタブとグループを描き、コールバック（`onLoad`・`get…`・`onAction`・`onChange`）を `--serve` の `ribbon` で呼ぶ（`Invalidate` で呼び直す。`ribbonUI()` は `onLoad` に渡したもの）。`Application.OnKey` のキーをシートの画面から `--serve` の `key` で起こす。`GetOpenFilename`・`FileDialog` はページのダイアログからブラウザーのファイル選択を開き、選んだファイルを Worker のメモリ上のファイルに置く。マクロが書いたファイルは［ファイル］からダウンロードし、`ThisWorkbook.Save` はページの保存にする。描き直したシートの画面は、ページが預かった表示の状態（リボンのタブ・スクロール）を保つ | RAS on web | §14.10.11、[RAS on web](site/guide/web.md) |
| 63 | 大きなブックと日常の利用（RAS on web）: ブックが変わったときは画面を作り直さず、表示のデータを送って変わったシートだけを描き直す（変わらないシートは名前だけ）。グリッドは見えている範囲の行と列だけを描き、スクロール・移動・印刷で描き足す（表示は 1 シート 100,000 行 × 1,000 列まで）。`Worksheet.PrintOut`・`PrintPreview` をページの印刷プレビューとブラウザーの印刷に渡す。PWA（`manifest.webmanifest` の `file_handlers`、サービス ワーカーのオフラインのキャッシュ）。リリースにページの zip を付け、サイトが前のマイナー版ごとのページを `app/<版>/app/` に置き、最新のページが埋め込みの `ras` に合う版のページにブックを渡す（IndexedDB） | RAS on web | §14.10.11、[RAS on web](site/guide/web.md) |
| 65 | セルの数式からの `@udf`: 互換レイヤー（`ras run`・`ras test`・RAS on web）で、ブックの数式とプログラムが書き込む数式から `@udf` の関数を呼ぶ。計算エンジン（GridCraft。xljs の vendor）に、名前の分からない関数をホストに尋ねる口（`Calc::user_functions`）を足し、互換レイヤーは計算の待っている呼び出しを JavaScript で実行して結果を返す（同じ引数の呼び出しは前の結果を使う）。`Application.Caller`・`ThisCell`・`Application.Volatile` | 互換レイヤー | §14.10.8 |
| 66 | オブジェクトとシートの設定の編集を、ブックを読み直さずに行う（RAS on web）: 図形・画像の追加、オブジェクトの移動・サイズ・書式・削除・複製・マクロの登録と、ウィンドウ枠の固定、表示（目盛線・見出し・ズーム・改ページ プレビュー）、シート見出しの色、シートの保護、ページ設定、印刷範囲、改ページ、入力規則、ハイパーリンク、メモ、コメント、名前の定義を、ブックのファイルの該当する部品だけを書き換えて行う。開いたままのブックは捨てず、セルを除いたファイルを読んでその設定だけを移し（名前が変わると、使っている数式を計算し直す）、変わったところだけを描き直す。セルに入力した内容はファイルに書かないまま残る。元に戻すは、シートの部品のセル以外の要素（と、ほかの部品）を前の内容に戻す（その後にセルが保存されていても戻せる）。60 万セルのブックで、1 回の編集が数秒（ファイルを開く 2 秒 + 全シートの描き直し 3 秒）から 0.2〜0.5 秒になった。処理中のサークルは 1 秒を超えたときだけ出す。オブジェクトの編集はマクロを有効にした後も同じ（シートの設定は項目の 69） | RAS on web | §14.10.11、[RAS on web](site/guide/web.md) |

項目の 16〜33 は、業務のマクロ（様式2Eチェッカーと、同じ作りの 5 つのチェッカー）を RAS に移植し、提出された報告書（数百冊）を Excel と突き合わせた作業（2026-12-01〜04）から出たものです。

項目の 40・42〜46 は、コードの整理（PR #192・#193）のあとに Excel 2021 と VS Code で確かめた作業（2026-12-06）から出たものです。

項目の 47 からは、7 の「シートプレビューに無い Excel の機能」を、シートプレビュー・`ras book edit`・互換レイヤーの 3 つに揃えて入れたものです。
