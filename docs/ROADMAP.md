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
| 15 | P3 | `ras typegen` と `vba:` インポート（§15.3、§14.7） | 参照設定のライブラリ（ADODB など）の型。タイプ ライブラリは Windows でしか読めないため、生成した `.d.ras` をリポジトリに置いて共有する |
| 15 | P3 | リボン（`@ribbon`、§12.5） | |

仕様のうち一部だけ実装している節（§6 リンター、§8 最適化、§11 `declare`、§13 VBA の罠の回避）の残りは、[実装状況](site/guide/status.md#言語コンパイラ) の補足にあります。

## CLI・プロジェクト

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 24 | P2 | プロジェクトの間で共有するモジュール | 6 つのチェッカーで、様式に依存しない部品（10 個）と同じ様式の部品（5〜9 個）を、プロジェクトのスクリプトで写し合っている。写し忘れ・向きの誤りが起きやすい。`ras.toml` で別のフォルダーのモジュールを取り込み、ビルド・テスト・`pack` で同じに扱う |
| 33 | P3 | ブックの全シートの検索（`ras book grep`） | シートプレビューの検索（Ctrl+F）に当たるものが CLI に無い（[対応表](book-operations.md#揃っていないところ) の 3） |
| 33 | P3 | プロジェクトの名前の変更（`ras project rename`） | フォルダー・ブック・`ras.toml` |
| 15 | P3 | `ras setup`・`ras pack --via-excel` | 今は未実装と表示して終了する |

## テスト・Excel での実行

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 10 | P2 | Windows の Excel への橋渡し（`ras agent`） | Mac・Linux で作ったものを本物の Excel で確かめる。Windows の機械に常駐させ、ネットワーク越しに同期・マクロの実行・`ras test --excel`・結果のブックの取得を行う。self-hosted runner の CI の例は [テスト](site/guide/test.md) に書いた |
| 3・7 | P2 | Excel の実機での確認: `ras test --excel` の失敗の差分（`.start/`）、テスト エクスプローラーから失敗したブックを開く導線 | 実装したが、Windows と Excel で動かしていない |
| 16・21 | P3 | VBA で実行するテストファイルで `mock*`・`printed`・`toMatchSnapshot`・`useWorkbook`・`simulate` を使えるようにする | 今はこれらを使うファイルを、ファイルごと JavaScript から COM で実行する（遅く、`ras pack` と同じ VBA を通らない）。`mock*` には、生成する VBA の呼び出しを差し替え可能にする必要がある |
| 22 | P3 | `ras excel run` がエラーを `RAS_LastError` で受け取る | 今はエラーのダイアログを読み取って知る。ダイアログを待たずに済む |
| 31 | P3 | ダイアログの応答の残り | VBA にしたテストでは、応答で閉じないときのエラーが 40040 になる（クラスのメソッドで起きたエラー全般の制限）。`Application.InputBox`・`GetOpenFilename` など Office 自身のダイアログには応答できない。`ras excel compare` に応答の指定が無い |

16 で調べて採らなかったもの: Excel を非表示にすると COM の呼び出しが 2〜4 倍速いが、`Worksheet.Activate` の違い（§14.12.7）のため最小化して表示したままにした。`ScreenUpdating = False` と、`IEnumVARIANT::Next` でのまとめ取りは効果が無かった。

## Excel との同期・ユーザーフォーム

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 15 | P3 | `vba/` の非管理モジュールのブックへの書き戻し（§14.9）、`ras sync --pull` | 今は取り出しだけ |
| 15 | P3 | ユーザーフォームのキー入力・マウスのイベント（§14.10.7）、`ControlSource` | |

ライブ同期（§14.1〜14.8）とユーザーフォーム（§14.11）の細かい残りは、[実装状況](site/guide/status.md#excel-との連携同期書き込みユーザーフォームexcel-での実行) の補足にあります。

## Excel 互換レイヤー

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 19 | P2 | 図形の位置とメモの、Excel の実機との突き合わせ | 自動テストはあるが、`tools/standin-check` で比べていない |
| 19 | P3 | フォーム・ActiveX コントロールの位置、セルの挿入・削除での図形の移動 | |
| 30 | P3 | 図形の名前を Excel の VBA と同じにする（「正方形/長方形 1」→「Rectangle 1」）、メモの枠の番号を作った順にする | |
| 25 | P3 | 外部リンクの更新・変更・解除（`BreakLink` など）、固定していない分割の保存 | |
| 26 | P3 | 別の Excel のユーザーフォームの表示（今はモーダルのフォームに応答できない）、別の Excel へのこの Excel のオブジェクトの受け渡し、`GetObject` で動いている Excel につなぐ、シートプレビューの実行モードでの `OnTime` | |
| 5 | P3 | 型定義にあって互換レイヤーに無いオブジェクト（`Characters`・`Validation` など）のメンバーの警告、実行するまで分からない引数（別のブックへのシートのコピーなど） | `ras check --target stand-in` の残り |

シートプレビュー・`ras book edit` にあって互換レイヤーに無い操作は、下の「3 つの入口を揃える」にあります。Excel と違う結果になる既知の点は [検証状況](site/guide/status.md#検証状況) にあります。

## シートプレビュー・ブックのツール

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 7 | P1 | 書き換えたブック（`ras book edit`・シートプレビューの編集）を Excel で開く確認 | 利用者のブックを書き換えるので、壊れたときの損害が大きい。セル・図形・コントロールの編集は Excel 2021 で確認済み（[検証状況](site/guide/status.md#検証状況)）。その後に足した編集（条件付き書式・入力規則・保護・名前・図形の効果など）で確認していないものを洗い出して確かめる |
| 27 | P2 | `ras book edit` / `ras book samples` での図形の複製、文字・位置で図形を選ぶ | 図形の追加（`shape`）と書き換え（`object`）はあるが、名前でしか選べない。報告書の図形は名前が重なる（「線吹き出し 2 (枠付き) 117」がいくつもある）ので、誤りを入れたテスト用のブックを作れない |
| 7 | P3 | Excel で開いているブックの編集 | 今はエラーにする |
| 7 | P3 | シートプレビューに無い Excel の機能 | グループ化・アウトライン、グラフの挿入、重複の削除、区切り位置、印刷・ページレイアウト・改ページ プレビュー、ブックの保護と共有、スレッド形式のコメント、色・アイコンでの絞り込み |
| 7 | P3 | シートプレビューの操作の細かい残り | 数式の入力中にほかのシートのセルをクリックして参照を入れる、Shift+ドラッグでの挿入、アイコンを 1 つずつ選んだアイコン セット、図形のグラデーション・線の種類・ぼかしと 3-D・文字の書式 |

ファイルの書き換えでは行わないもの（Excel で行う）: テーブルの列をまたぐ列の挿入・削除、ピボットテーブルのあるシートでの挿入・削除。`ras book view` が作るブラウザー用の HTML は読み取り専用です。

## 3 つの入口を揃える

シートプレビュー（人間）・`ras book edit`（AI・スクリプト）・Excel 互換レイヤー（RAS のプログラム）は、同じブックを操作するのに、できることが揃っていません。操作ごとの対応と、揃っていないところの一覧は [ブックの操作の対応表](book-operations.md) にあります。シートプレビューと `ras book edit` は同じ編集（`Op`）を通るので、主な差は互換レイヤーと `ras book dump` にあります。

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 34 | P2 | 互換レイヤーで図形・画像・コントロールを挿入する（`Shapes.addShape` / `addTextbox` / `addLine` / `addPicture` / `addFormControl`、`OLEObjects.add`）、回転・重なり順 | `ras book edit` の `shape`・`picture`・`control`・`activeX`・`object` と同じ実装を呼ぶ。図形を作るマクロを Excel なしで確かめられない |
| 35 | P2 | 互換レイヤーのテーブル（`ListObjects`）・入力規則（`Validation`）・条件付き書式（`FormatConditions`） | 読み取りから。`table`・`validation`・`conditional` と同じ実装を呼ぶ。今はメンバーが無く、エラー 438 になる |
| 36 | P2 | `ras book dump` / `diff` にハイパーリンク・図形と画像とコントロール・ウィンドウ枠の固定と表示の設定・シートの保護・外部リンクを出す | AI が `ras book edit` の `object`・`link` を使う前に今の状態を知る手段が無い。27（文字・位置で図形を選ぶ）の前提 |
| 37 | P3 | 互換レイヤーの `Range.autoFill`・`replace`・`characters`、`fillUp` / `fillLeft` | `autofill`・シートプレビューの置換・`set` の `runs` に当たる |
| 38 | P3 | シートプレビュー・`ras book edit` に、重複の削除・フィルターオプション・表示の設定（倍率・枠線・見出し）の保存・印刷範囲を足す | 互換レイヤーにはある（`removeDuplicates`・`advancedFilter`・`Window`・`PageSetup.printArea`） |
| 39 | P3 | CLI の入口の使い分けをヘルプとガイドに書く、`fit`（自動調整）を CLI から単独で使えるようにする | シートは `ras sheet`（`objects/` も変える）と `--op sheet`（ブックだけ）、セルは `--set` などのフラグと `--op` の 2 通りがある |

新しい操作を足すときは、`Op` → シートプレビューの画面 → 互換レイヤーのメンバーの順に 3 つとも足し、対応表を更新します。34〜39 の優先度は案です。

## 開発の基盤

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 20 | P3 | gridcraft-core の修正を xljs に戻す | `vendor/gridcraft-core` は xljs のものに 2 つの修正を加えたもの（[README](../vendor/gridcraft-core/README.md)）。xljs に同じ修正を入れたら、`vendor/` と `Cargo.toml` の `[patch]` を外す |
| — | P3 | 32bit Office・macOS での検証 | `RAS_Rebase` の 32bit 側のオフセット、macOS での `ras run`・`ras test` |

## 実装済みの項目

番号を引くための一覧です。内容は右の場所にあります。

| # | 機能 | 分類 | 場所 |
|---|---|---|---|
| 1 | テスト（`ras test`。`--excel`・スナップショット・並行実行・`simulate`） | テスト | §14.12、[テスト](site/guide/test.md) |
| 2 | CLI からの実行（`ras run`。`--arg`・`--event`） | CLI | §14.13、[Excel なしで動かす](site/guide/run.md) |
| 3 | ブックをテキストで見る・比べる（`ras book dump` / `diff`。`--styles`） | ブックのツール | §14.14、[ブックを見る・比べる](site/guide/book.md) |
| 4 | 機械可読の診断（`--message-format json`）とエラーの説明（`ras explain`） | CLI | §14.15 |
| 5 | 互換レイヤーで使えない API の事前警告（`ras check --target stand-in`） | 互換レイヤー | §14.15 |
| 6 | ダイアログ・外部呼び出しの置き換え（`ras run` のオプション、`launch.json` の `answers`） | 実行 | §14.13、[Excel なしで動かす](site/guide/run.md) |
| 7 | シートの表示と編集（シートプレビュー、`ras book view` / `edit`） | シートプレビュー | §14.14、[ブックを編集する](site/guide/book-edit.md) |
| 8 | AI 向けの短いドキュメント（`AGENTS.md`・[早見表](cheatsheet.md)・`llms.txt`） | CLI | [AI エージェントと使う](site/guide/ai.md) |
| 9 | 生成 VBA の構文検査（32bit / 64bit、`E0904`） | コンパイラ | §13.8 |
| 10 | Windows と Excel のある self-hosted runner での CI の例（`ras agent` は上） | テスト | [テスト](site/guide/test.md) |
| 11 | 互換レイヤーと Excel の突き合わせ（`tools/standin-check`）と対応状況の一覧（`ras doc --stand-in`） | 互換レイヤー | [検証状況](site/guide/status.md#検証状況)、[対応状況](standin-members.md) |
| 12 | API・型定義を CLI で引く（`ras doc`） | CLI | §14.15 |
| 13 | ロケール・数値精度の違いの警告（`I0520`） | コンパイラ | §14.10.5 |
| 14 | 入力用ブックの生成（`ras book new`・`ras book samples`） | ブックのツール | §14.14、[ブックを見る・比べる](site/guide/book.md) |
| 16 | テストを VBA にして Excel の中で実行する（残りは上） | テスト | §14.12.7 |
| 17 | 落ちやすい変換の警告（`W0315`） | コンパイラ | §2.6.6 |
| 18 | シートの名前・見出しの部分一致の警告（`W0316`・`W0317`） | コンパイラ | §13.4 |
| 19 | 互換レイヤーの図形の位置・メモ（残りは上） | 互換レイヤー | §14.10.8 |
| 21 | `ras test --excel` で `ras pack` と同じ VBA を通す、JavaScript で実行したファイルと理由の表示 | テスト | §14.12.7 |
| 22 | 非対話のエラー（`RAS_ErrorDialogs`・`RAS_LastError`） | 言語 | §12.4.1 |
| 23 | 中断された `ras test --excel` の Excel の後片付け | テスト | §14.12.7 |
| 25 | 互換レイヤーのウィンドウの情報（`Window`・外部リンク・テーブルのフィルターの `FilterMode`） | 互換レイヤー | §14.10.8 |
| 26 | 互換レイヤーの別の Excel（`CreateObject("Excel.Application")`）・`Application.OnTime`・`Application.Run` でプロジェクトの関数を呼ぶ（残りは上） | 互換レイヤー | §14.10.8 |
| 28 | 2 次元配列の行の取り出し（`m[i]`）・`for...of`・`push` | 言語 | §4.5 の「2 次元配列の行」 |
| 29 | VBA の 1 プロシージャ 64KB の上限の事前検出（`W0903`、インライン展開の打ち切り） | コンパイラ | §8.2、§13.8 |
| 30 | 互換レイヤーの残りの違い（`strConv`・`format` の日付・メモの枠・`DisplayFormat`） | 互換レイヤー | §14.10.8 |
| 31 | ダイアログを Excel で通しで確かめる（`answerDialog`、`ras run --dialog`、`ras excel run --dialog` / `--msgbox` / `--inputbox`） | テスト | §14.11.15、§14.17 |

項目の 16〜33 は、業務のマクロ（様式2Eチェッカーと、同じ作りの 5 つのチェッカー）を RAS に移植し、提出された報告書（数百冊）を Excel と突き合わせた作業（2026-12-01〜04）から出たものです。
