# ロードマップ

Mac・Linux・Excel の無い Windows で、RAS と VS Code だけでマクロを開発するのに足りないもののうち、**これから行う作業だけ**を書きます。

| 知りたいこと | 場所 |
|---|---|
| 実装されているもの・仕様との違い・細かい残り・検証した環境 | [実装状況と検証](site/guide/status.md) |
| リリースごとの変更 | [CHANGELOG](../CHANGELOG.md) |
| シートプレビュー・`ras book edit`・Excel 互換レイヤーでできる操作の対応と差 | [ブックの操作の対応表](book-operations.md) |
| 互換レイヤーのメンバーごとの対応 | [Excel 互換レイヤーの対応状況](standin-members.md) |

仕様の節番号は [RAS_Language_Specification.md](RAS_Language_Specification.md) のもの。`#` は項目の番号で、コミットやほかのドキュメントから「ROADMAP の 16」のように参照するため、実装が済んでも付け替えません。

| 優先度 | 意味 |
|---|---|
| P1 | 無いと手戻りや推測が多くなるもの |
| P2 | 開発体験を大きく良くするもの |
| P3 | あると便利なもの・残っている仕様の実装 |

同じ優先度の中では、表の上にあるものから着手します。

## ブックのモデルの一本化

ブックの状態を spreadsheet-core（umya-spreadsheet のフォーク）1 か所で持ち、編集もそこで行う。

方針:
- 編集は spreadsheet-core で行う。`ras book edit`・シートプレビュー・RAS on web・互換レイヤーは spreadsheet-core の編集を呼ぶだけにし、互換レイヤーの JS は状態を持たないラッパーにする。
- spreadsheet-core が型で読まない要素・属性は、木（`tree::Tree`・`tree::Unknown`）で元の位置ごと持って書き戻す。参照を含むもの・編集するものは型付きにする。
- 編集はすべてコマンドを通す。コマンドは対象の ID と確定した値だけを持ち、spreadsheet-core が適用して逆のコマンドを返す（元に戻す・やり直し・記録と再生の単位）。名前・`find`・省略などは入口がコマンドを作るときに解決する。マクロの書き込みもコマンドで渡すが、元に戻す履歴には入れない。リアルタイムの共同編集は予定しない。

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 75 | P2 | 書き出しを spreadsheet-core に揃え、編集の経路を 1 本にする | `ras book edit`・シートプレビュー・RAS on web を、spreadsheet-core のブックに編集をして spreadsheet-core で書き出す形にし、`patch`（XML の文字列の書き換え）を消す。RAS on web のマクロを有効にした後の編集（シートの設定・上限を超える範囲）、シートの追加・削除・移動・名前の変更、名前の定義、外部リンク、フィルター オプション、行・列・セルの挿入と削除も、ファイルを書いて読み直さずに開いたままのブックで行う形になる（項目の 69・72 はここに含めた）。`patch::apply` は spreadsheet-core のブックに編集をして書き出し、エディタ（`patch/live.rs`・RAS on web）はすべての編集を開いたままのブックで行う（2026-12-13。ファイルの部品を書き換える経路のコードは消した）。シートの追加・削除・名前の変更、グラフ・図形・コントロール・ActiveX の `Op` も spreadsheet-core で行う（VBA のプロジェクトをシートに合わせるところは `ras-ovba`）。残り: 報告書などの実際のブックでも、spreadsheet-core の `tests/round_trip_drops.rs` と同じテストをする（公開できる Excel 保存のブックが要る） |
| 79 | P3 | 範囲を演算子に渡す動く範囲を写さない | `SUMPRODUCT(($A$2:A2=A2)*1)` のような数式は、今も数式ごとに範囲を配列に写す。縮むのは半分までなので、遅いブックが出てから行う |

## RAS on web

`ras pack --web` で書き込んだブックを、ブラウザーで開いてマクロを動かすページ（§14.9.7・§14.10.11、[RAS on web](site/guide/web.md)）。ブックの編集の経路は上の 75 で変わる。

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 82 | P2 | ブックの VBA をそのまま動かす（§14.10.12）の残りの違い | Excel 2021 で `Check-StandIn.ps1 -Only vba` を実行し、`tools/standin-check/vba` の 14 本がすべて Excel と同じ出力になることを行の空白まで確かめた（2026-12-19。`Debug.Print` の書式、実際のブックの書き方 `Habits.bas`、`Option Explicit` の無いモジュール、`End`、`Option Compare Text`、`DataObject`・`UserForms`・`CommandBars`）。実際のブック（公開されている Summetry と、手元の業務ブック 3 冊）で動かないプロシージャを数えて原因を直した（Summetry は 1284 個中 36 → 0 個。業務ブックは何も動かなかったものが 174 個中 4・313 個中 7・241 個中 3 個。残りは VBA でもコンパイル エラーになる誤り）。RAS on web で、VBA だけのブックの変換・マクロの一覧からの実行・フォーム・`End` をブラウザーで通しで確かめた（その中で、RAS on web で `debug.print` の出力が［出力］に出ない不具合を直した）。残り: (1) 既知の違い（`known.txt`）: 数値リテラルの型（VBA は小さい整数が `Integer`、RAS の実行では `Long`）。(2) `AddressOf`・ユーザー定義型どうしの `LSet` への対応。`Class_Terminate` は、ほかへ渡さないローカル変数だけ呼ぶ簡易版（2026-12-19）。ほかへ渡したもの・`Collection` に入れたものも VBA と同じ時点で呼ぶには、`Class_Terminate` を持つクラスの参照の数を数える必要がある。(3) `ras pack` で作ったブック（RAS のソースから動かすもの）の VBA は、ランタイムのモジュール（`RAS_*`）を変換しないため大半が動かない（変換せずに案内を出すのがよい）。(4) LibreOffice の VBA 互換テスト（`tools/standin-check/lo`。Excel で動く 91 本のうち 86 本が Excel と同じ結果）で Excel と違う 5 本: `Variant` に入れた `Nothing` の `IsObject`（ランタイムが `Empty` と `Nothing` を区別しない）、`Rate` の下の桁（Excel の反復の止め方が分からない）、`Collection` のキーの `ß` / `ẞ`、エラーの説明に RAS が足す詳細（`(count)`）、数値リテラルの型 | P3 | Excel の実機での確認 | 埋め込みが Microsoft 365・Excel for the web での保存で残ること。Excel 2021 では確認した（2026-12-14: 上書き・名前を付けて・`.xlsb`・`.xlsb` から `.xlsm` で残り、`ras unpack --web` で同じソースが取り出せる。`ras sync` は開いているブックに書き・変わったソースで置き換え・同じなら触らず・`web = false` で消し、保存したファイルもそうなる） |

## テスト・Excel での実行

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 16・21 | P3 | VBA で実行するテストファイルで `mock*`・`printed`・`toMatchSnapshot`・`useWorkbook`・`simulate` を使えるようにする | 今はこれらを使うファイルを、ファイルごと JavaScript から COM で実行する。`mock*` には、生成する VBA の呼び出しを差し替え可能にする必要がある |
| 10 | P3 | Windows の Excel への橋渡し（`ras agent`） | Windows の機械に常駐させ、Mac・Linux からネットワーク越しに同期・マクロの実行・`ras test --excel`・結果のブックの取得を行う |

## シートプレビュー・ブックのツール

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 7 | P3 | Excel で開いているブックの編集 | 今はエラーにする |
| 7 | P3 | シートプレビューに無い Excel の機能 | ブックの共有（レガシの共有ブックと変更履歴）、スレッド形式のコメントとメンション（@）の Microsoft 365 での確認。済み（2026-12-16）: スレッド形式のコメントのメンション（@ で人を選ぶ。Microsoft 365 の形で保存）、シートプレビューの操作の細かい残り（数式の入力中にほかのシートのセルをクリックして参照を入れる、Shift+ドラッグでの挿入、アイコンを 1 つずつ選んだアイコン セット、図形のグラデーション・線の種類・ぼかしと 3-D（面取り）・文字の書式） |
| 81 | P3 | ふりがな | ふりがな（`rPh`）を読む `PHONETIC` と、互換レイヤーの `Range.Phonetics`・`Phonetic`（`Visible`・`Font` を含む）・`SetPhonetic`、`Characters.PhoneticCharacters`、`Application.GetPhonetic`、シートプレビューの「ふりがなの表示」「ふりがなの編集」（Alt+Shift+↑）「ふりがなの設定」（種類・配置・フォント）と `ras book edit` の `phonetic` はある（2026-12-15。読みは Windows では MS-IME から作り、MS-IME の無い環境では付けない。シートプレビューと `ras book edit` では読みを入力する）。残り: Excel 2021 での確認（ふりがなを表示したときの行の高さ、空のセルとの行・列全体の `ph`、Excel 以外で作ったブックの 2 番目のフォントがふりがなのフォントでないときの描き方）。済み: (1) 互換レイヤー（上）。(2) ふりがなだけを変えたときに `PHONETIC` を計算し直す（`Book::set_phonetics`）。(3) セルに値を書いたときのふりがなは Excel 2021 に合わせた（2026-12-15: 値を書くと同じ文字列でも読みは消え、文字列から文字列なら種類は残り、数値・数式・クリアでは種類も消える。コピー・すべてと値の貼り付け・切り取り・並べ替え・オートフィルでは読みと種類が付いていき、数式・数式と数値の書式・値と数値の書式の貼り付けではどちらも付かない）。(4) シートプレビューでのふりがなの表示・編集・設定と `ras book edit` の `phonetic`、`Phonetic.Visible`（2026-12-15: 表示するとセルの `ph` を範囲のすべてのセル（行・列全体ではセルのある範囲）に付け、文字の上にルビで描き、高さを設定していない行はふりがなの行の分だけ高くする。ふりがなのフォントはスタイルシートのフォントで、`phoneticPr` の `fontId` が指す。そのフォントが標準のフォントより小さくないとき（Excel 以外で作ったブック）は、標準のフォントの 6/11 の大きさで描く）。`Phonetic.Font`（2026-12-15: `Name`・`Size`・`Bold`・`Italic`・`Underline`（一重・二重・会計を含む）・`Color`・`ColorIndex` をブックに保存し、ほかの設定は実行中だけ覚えておく）。(5) は Excel 2021 で確認して合わせた（2026-12-14: 読みの無い文字列はシートの既定の種類、読みがあり `phoneticPr` の無い文字列はシートによらず半角カタカナ、数式のセルとスピルした値は空の文字列、結合セルの左上以外は空の文字列。ファイルの数式の `PHONETIC` の引数は参照のまま読む） |

## 言語・コンパイラ

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 32 | P3 | 予約語との衝突を減らす（`local`・`inline`・`resume`・`write`） | 自然な名前とぶつかる |

## 開発の基盤

| # | 優先度 | 作業 | メモ |
|---|---|---|---|
| 41 | P3 | VBA の構文解析をクレートに分ける | 字句解析と構文解析（`ras-compiler/src/vba2ras/` の `lex.rs`・`ast.rs`・`parse.rs`）を依存の無いクレート（`ras-vba` など）に出し、`declarations` をその上に作り直してから、出力（`emit/`）を分けるか決める |
| — | P3 | 32bit Office・macOS での検証 | `RAS_Rebase` の 32bit 側のオフセット、macOS での `ras run`・`ras test` |

## 実装済みの項目

番号を引くための一覧です。内容は右の場所にあります。

| # | 機能 | 分類 | 場所 |
|---|---|---|---|
| 1 | テスト（`ras test`。`--excel`・スナップショット・並行実行・`simulate`） | テスト | §14.12、[テスト](site/guide/test.md) |
| 2 | CLI からの実行（`ras run`。`--arg`・`--event`） | CLI | §14.13、[Excel なしで動かす](site/guide/run.md) |
| 3 | ブックをテキストで見る・比べる（`ras book dump` / `diff`。`--styles`） | ブックのツール | §14.14、[ブックを見る・比べる](site/guide/book.md) |
| 4 | 機械可読の診断（`--message-format json`）とエラーの説明（`ras explain`） | CLI | §14.15 |
| 5 | 互換レイヤーで使えない API の事前警告（`ras check --target stand-in`） | 互換レイヤー | §14.15、§14.10.8 |
| 6 | ダイアログ・外部呼び出しの置き換え（`ras run` のオプション、`launch.json` の `answers`） | 実行 | §14.13、[Excel なしで動かす](site/guide/run.md) |
| 7 | シートの表示と編集（シートプレビュー、`ras book view` / `edit`）。すべての編集を Excel で開いて確認（残りは上）。図形の文字は Excel 2021 と同じ範囲で切り、「テキストに合わせて図形のサイズを調整する」は図形の種類の文字の領域で高さを決め、行の高さは文字とフォントで変える（2026-12-14） | シートプレビュー | §14.14、[ブックを編集する](site/guide/book-edit.md) |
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
| 25 | 互換レイヤーのウィンドウの情報（`Window`・外部リンク・テーブルのフィルターの `FilterMode`） | 互換レイヤー・ブックのツール | §14.10.8、§14.14 |
| 26 | 互換レイヤーの別の Excel（`CreateObject("Excel.Application")`）・`Application.OnTime`・`Application.Run` でプロジェクトの関数を呼ぶ | 互換レイヤー | §14.10.8 |
| 27 | `ras book edit` / `ras book samples` の図形の複製（`duplicate`）、文字・位置で図形を選ぶ（`find`） | ブックのツール | §14.14、[ブックを編集する](site/guide/book-edit.md) |
| 33 | ブックの全シートの検索（`ras book grep`）、プロジェクトの名前の変更（`ras project rename`） | CLI・ブックのツール | §7.3、§14.14、[ブックを見る・比べる](site/guide/book.md) |
| 34 | 互換レイヤーで図形・画像・コントロールを追加する（`Shapes.AddShape` / `AddTextbox` / `AddLine` / `AddPicture` / `AddFormControl`、`OLEObjects.Add`）、回転・重なり順（ブックに保存し、実行中の表示にも出す。2026-12-09） | 互換レイヤー | §14.10.8 |
| 35 | 互換レイヤーのテーブル（`ListObjects`。読み取り）・入力規則（`Range.Validation`）・条件付き書式（`Range.FormatConditions`） | 互換レイヤー | §14.10.8 |
| 36 | `ras book dump` / `diff` にハイパーリンク・図形とコントロール・表示・シートの保護・外部リンクを出す | ブックのツール | §14.14、[ブックを見る・比べる](site/guide/book.md) |
| 37 | 互換レイヤーの `Range.AutoFill`・`FillUp` / `FillLeft`・`Replace`・`Characters` | 互換レイヤー | §14.10.8 |
| 39 | CLI の入口の使い分け（`ras book edit` / `ras sheet` のヘルプ、[ブックを編集する](site/guide/book-edit.md#どれを使うか)、プロジェクトのブックへの `--op sheet` の警告） | `ras book edit`・互換レイヤー | §14.10.8、§14.14、[ブックを編集する](site/guide/book-edit.md) |
| 38 | シートプレビュー・`ras book edit` の重複の削除・フィルター オプション・表示の設定（倍率・目盛線・見出し・改ページ プレビュー）の保存・印刷範囲・改ページ、シートプレビューの改ページ プレビュー、互換レイヤーの `HPageBreaks` / `VPageBreaks`・`Range… | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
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
| 31 | `ras excel run` の `Application.InputBox`・ファイルのダイアログへの応答、`ras excel compare` の応答の指定 | テスト | §14.17、§14.11.15 |
| 47 | グループ化・アウトライン | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 48 | グラフの挿入と変更 | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 49 | 区切り位置 | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 50 | 印刷・ページ レイアウト表示・ページ設定 | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 51 | 改ページ プレビューでの区切りのドラッグ | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 52 | ブックの保護（シート構成） | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 53 | スレッド形式のコメント | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 54 | 色・アイコンでの絞り込み | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 55 | 色・アイコンでの並べ替え | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 56 | ページ レイアウト表示でのセルへの直接入力 | シートプレビュー | [ブックの編集](site/guide/book-edit.md) |
| 57 | ページ設定の残り | シートプレビュー・`ras book edit`・互換レイヤー | [ブックの編集](site/guide/book-edit.md)、§14.10.8 |
| 58 | テーブルのフィルター | シートプレビュー・`ras book edit` | [ブックの編集](site/guide/book-edit.md) |
| 59 | テーブルの自動拡張・集計列・構造化参照の入力 | シートプレビュー・`ras book edit` | [ブックの編集](site/guide/book-edit.md) |
| 60 | コメントを Microsoft 365 の Excel の表示に揃える | シートプレビュー | [ブックの編集](site/guide/book-edit.md) |
| 61 | 編集を 1 つのモードに（RAS on web） | RAS on web | §14.10.11、[RAS on web](site/guide/web.md) |
| 62 | 入口を Excel と揃える（RAS on web） | RAS on web | §14.10.11、[RAS on web](site/guide/web.md) |
| 63 | 大きなブックと日常の利用（RAS on web） | RAS on web | §14.10.11、[RAS on web](site/guide/web.md) |
| 65 | セルの数式からの `@udf`（条件付き書式・入力規則・`Evaluate`・ほかのブックを参照する数式からも） | 互換レイヤー | §14.10.8 |
| 66 | オブジェクトとシートの設定の編集を、ブックを読み直さずに行う（RAS on web） | RAS on web | §14.10.11、[RAS on web](site/guide/web.md) |
| 67 | 行・列・セルの挿入と削除、並べ替え、フィルターを、開いたままのブックの上で行う（RAS on web） | RAS on web | §14.10.11、[RAS on web](site/guide/web.md) |
| 68 | 残りの編集を、ブックのファイルを読み直さずに行う（RAS on web） | RAS on web | §14.9.7 |
| 70 | ハイパーリンクのあるセルの列の幅 | 互換レイヤー | spreadsheet-core の README |
| 73 | ブックのモデルの一本化の土台（spreadsheet-core） | 開発の基盤 | spreadsheet-core の README の 5 |
| 74 | 描画のオブジェクトのモデルと編集を spreadsheet-core に | 開発の基盤 | spreadsheet-core の README の 2.3〜2.8 |
| 75 | 書き出しを spreadsheet-core に揃えるための確かめ | 開発の基盤 | spreadsheet-core の README の 4・6.5 |
| 78 | 描画の `mc:AlternateContent` を spreadsheet-core の型に | 開発の基盤 | spreadsheet-core の README の 5・2.3・2.5 |
| 79 | 範囲を読む数式の計算で、同じ範囲を数式ごとに読み直さない（範囲の配列と検索の索引を計算 1 回分だけ持つ、条件の判定を文字列の番号で行う、同じ形の数式が木を共有する、行と一緒に動く範囲を写さない） | ブックのモデル | spreadsheet-core の `gridcraft/calc/src/recalc/blocks.rs`・`functions/src/block.rs`、xljs の `docs/design/calc-design.md` |
| 76 | GridCraft のモデルを spreadsheet-core に移した（計算エンジンはキャッシュだけを持つ） | ブックのモデル | spreadsheet-core の README の 2.9・2.10、xljs の `docs/design/calc-design.md` 3 章 |
| 80 | 計算エンジンを spreadsheet-core（umya-spreadsheet のフォーク）に移した | 開発の基盤 | spreadsheet-core の README の 2.10、`gridcraft/README.md` |
