---
title: ブックを編集する
description: VS Code のシートプレビュー・プレイグラウンドのグリッドでの Excel と同じ操作と、ras book edit（--set・--op）でのコマンドラインからの編集。
---

ブックのファイルを、Excel を使わずに編集できます。VS Code のシートプレビュー（「RAS: ブックをシートプレビューで表示」「RAS: シートプレビューを表示」）とプレイグラウンドの「ブック」タブでは Excel と同じ操作で、コマンドラインでは `ras book edit` で編集します。どちらも同じ仕組みで、変わったところだけをブックのファイルに書き戻します（[書き込みの仕組みと制限](#書き込みの仕組みと制限)）。

ブックの中身を見る・比べる・表示するコマンドは [ブックを見る・比べる](book.md) にあります。

## グリッドでの操作

VS Code のシートプレビュー（「RAS: ブックをシートプレビューで表示」「RAS: シートプレビューを表示」）では、ブックのファイルを Excel と同じ操作で編集できます。操作は Excel のリボン（ホーム・挿入・ページ レイアウト・数式・データ・校閲・表示・開発のタブ）と同じ配置で、タブをダブルクリックするとリボンを折りたたみます。RAND・NOW などの揮発性関数は、Excel と同じくセルの編集で再計算し、図形の移動・サイズや文字・書式の変更、表示の切り替えでは再計算しません（編集用の表示はファイルに保存された値を表示します。読み取り専用の `ras book view` は Excel でブックを開いたときと同じく再計算します）。

| 操作 | キー・マウス |
|---|---|
| 選択 | クリック・Shift+クリック・ドラッグ、行番号・列見出し（行・列全体）、矢印キー・Tab・Enter・Home・Ctrl+Home・Ctrl+矢印・PageUp / PageDown・Ctrl+A。Ctrl+クリック・Ctrl+ドラッグで離れた範囲を足します（書式・クリア・Ctrl+Enter の入力は範囲ごとに行います） |
| セルの入力 | 文字を打つ（上書き）、F2・ダブルクリック・数式バー（今の内容を編集）。Enter / Tab で確定、Ctrl+Enter で選択範囲の全セルに入力、Alt+Enter でセル内の改行、Esc で取り消し。数式の関数名の候補は Tab で、↑↓ で選んだ後は Enter でも入力します（入力済みの `RAND(` の `(` の前にカーソルを置いても候補を出し、選ぶと関数名だけを置き換えます）。候補の一覧は選んでいる関数の説明を横に出し、関数と引数の名前の説明は表示言語（日本語・英語）で出します。`MATCH` の照合の種類・`VLOOKUP` の検索方法・`ARRAYTOTEXT` の書式・`SUBTOTAL` の集計方法・財務関数の基準のように、決まった値を取る引数では、値とその意味の一覧を出します。数式バー右端の ▾ で数式バーを複数行に広げると（下端のドラッグで高さを変えられる）、ほかの関数を含む（または含まれる）引数が 2 つ以上の関数の呼び出しのうち、バーの幅に収まらないものを引数ごとの行に分けてインデントして表示します。入力中も `(`・`,`・`)` を打つたびに整え直し、確定するときは整形で入れた空白と余分な空白を詰めて書き込みます。数式のカッコは深さごとに色を変え、入力中はカーソルの直前（なければ直後）のカッコとその対応するカッコを枠で強調します（対応する `(` のない `)` は赤）。数式バーの虫のボタンを押すと、アクティブセルの数式をデバッグ表示にします: ほかの関数の呼び出しを引数に含む呼び出しを引数ごとの行に分け（`SUM(A1:A10)` のように含まないものは 1 行のまま）、各行の右に、デバッガーの行の値のように、引数の値と関数の戻り値（`SUM → 55`）、数式全体の値を、そのセルにあるものとして計算して表示します。範囲・配列は先頭の 5 個と件数（`(10) [1, 2, 3, 4, 5, …]`）を出し、三角をクリックするとすべての値（2 次元は表）を開きます。長い文字列は途中で省略し（マウスを置くと全体）、値が画面からはみ出さないようにしています。`LET` の中は前の名前の値を使って計算し、`LAMBDA` の中は計算しません |
| 数式の参照 | 数式の入力中に、セル・行番号・列見出しをクリック（ドラッグ・Shift+クリックで範囲）、または矢印キー（Shift で範囲）で参照を入れる。F4 で `$` を切り替える |
| 関数の入力候補 | 数式の入力中に、打った文字で始まる関数と名前の一覧（↑↓ で選び Tab で入力）と、関数の引数のヒント |
| 今日の日付・今の時刻 | Ctrl+; / Ctrl+: |
| 入力規則のリスト | セルの右のボタン（Alt+↓）から選ぶ。「停止」のリストに無い値は入力できません |
| 移動・検索・置換 | 名前ボックス（セル番地・範囲・定義された名前）、F5 / Ctrl+G（ジャンプ）、Ctrl+F（検索）、Ctrl+H（置換。「すべて置換」は 1 回で元に戻せます） |
| 名前の定義 | 数式 > 定義された名前の「名前の管理」（Ctrl+F3。Excel と同じダイアログ: 名前・値・参照範囲・範囲・コメントの一覧、新規作成・編集（ダブルクリックでも）・削除、選んだ名前の参照範囲の変更。OK でまとめて書き込む）と「名前の定義」（新しい名前: 名前・範囲（ブック／シート）・コメント・参照範囲（既定は選択範囲））。名前を変えると、その名前を使う数式も新しい名前に書き換えます（`name` の編集） |
| クリア | Delete / Backspace（数式と値。書式は残ります） |
| コピー・切り取り・貼り付け | Ctrl+C / Ctrl+X / Ctrl+V（数式の参照は Excel と同じにずれ、書式も貼り付きます。ほかのアプリケーションのタブ区切りテキストも貼り付けられます）。選択範囲の枠のドラッグで移動（Ctrl でコピー） |
| 形式を選択して貼り付け | ホームの「貼り付け」の ▾、右クリックの「値の貼り付け」「形式を選択して貼り付け…」、Ctrl+Alt+V（値・数式・書式・列幅など、演算、空白セルを無視する、行列を入れ替える） |
| 下・右へコピー | ホームの「フィル」、Ctrl+D / Ctrl+R |
| 行・列・セルの挿入と削除 | ホームの「挿入」「削除」、行番号・列見出し・セルの右クリックのメニュー、Ctrl++ / Ctrl+-（セルを選んでいるときは、動かす向きを選ぶダイアログが出ます） |
| 書式 | ホームのフォント・配置・数値（フォント名（システムのフォントから。プレイグラウンドでは最初に一覧を開いたときにブラウザーがフォントへのアクセスの許可を求める）・サイズ・サイズの拡大と縮小・太字・斜体・下線・罫線・塗りつぶしの色・フォントの色・配置・折り返し・表示形式・通貨・パーセント・桁区切り・小数点以下の桁数）と「クリア」、Ctrl+B / Ctrl+I / Ctrl+U / Ctrl+5（取り消し線）。「セルの書式設定」（Ctrl+1、右クリック、フォント・配置・数値グループ右下のボタン、表示形式の一覧の「その他の表示形式…」）は、図形の書式設定と同じく右のペイン（左端のドラッグで幅を変えられる）に Excel のダイアログと同じ項目をアイコンのタブで出し、変えた項目をその場で書き込みます: 表示形式（数値・通貨・日付・時刻・パーセンテージ・ユーザー定義など、サンプル付き。日付は和暦も。空のセルにも設定できる）・文字（フォント: フォント名・スタイル・サイズ・下線・色・標準フォント、文字飾り: 取り消し線・上付き・下付き、塗りつぶしも反映したプレビュー、配置: 横位置・インデント・縦位置・折り返し・縮小・セルの結合・縦書きと角度・文字の方向）・塗りつぶしと罫線（背景色・パターンの色と種類、罫線は線のスタイルと色、なし・外枠・内側、各辺と斜線はボタンかプレビューのクリックで）・プロパティ（保護（ロック・表示しない）、選択範囲に適用されている条件付き書式のルール（クリックでルールの管理を開く）、選択範囲を参照する名前の定義（クリックでその範囲を選択））。タブの並び（文字 → 塗りつぶし → プロパティ）と項目の名前は、図形・コントロールのペインと揃えています。和暦は表示（`ggge`・`[$-ja-JP-x-gannen]` の元年・組み込みの和暦の書式）も入力（`R1/5/1`・`令和元年5月1日`）もでき、和暦のセルでは数式バーも `R1/5/1` と表示します |
| 結合 | ホームの「セルを結合して中央揃え」（▾ から横方向に結合・セルの結合・セル結合の解除） |
| 列の幅・行の高さ | 列見出し・行番号の境目をドラッグ（ダブルクリックで内容に合わせる）。ホームの「書式」・見出しの右クリックで数値の指定・自動調整・非表示・再表示 |
| グループ化・アウトライン | データの「グループ化」（Shift+Alt+→）・「グループ解除」（Shift+Alt+←。▾ から「アウトラインのクリア」）・「詳細データの表示」「詳細を表示しない」。行・列全体を選んでいればその行・列を、セルを選んでいれば行か列かを聞くダイアログで選びます。グループ化すると、行番号の左（列は列見出しの上）に Excel と同じ線とボタンが出ます: − で折りたたみ、＋ で展開、1 2 3 でそのレベルまで表示。アウトライン グループ右下のボタンで、集計行をデータの下に置くか・集計列をデータの右に置くかを設定します（テーブルのあるシートでは変更できません。Excel と同じ）。保護したシートではグループ化・折りたたみはできません |
| 並べ替え・フィルター | ホームの「並べ替えとフィルター」、データの昇順・降順・並べ替え（複数の列で）・フィルター（Ctrl+Shift+L）・クリア、見出しの ▾ から並べ替え・値を選んで絞り込み、数値フィルター・テキスト フィルター（2 つまでの条件）・トップテン・色フィルター（その列のセルが表示している塗りつぶしの色・フォントの色・条件付き書式のアイコンから選ぶ。「塗りつぶしなし」「自動」「セルのアイコンなし」も。条件付き書式が付けた色も対象）。データの「詳細設定」（フィルター オプションの設定: リスト範囲・検索条件範囲・抽出範囲、選択範囲内か指定した範囲か、重複するレコードは無視する。選択範囲内で絞り込んだ行は「クリア」で再表示）。データの「重複の削除」（列を選び、先頭行を見出しとして使うか。削除した数と残った数を Excel と同じメッセージで表示） |
| 区切り位置 | データの「区切り位置」で、選んでいる 1 列のセルの文字を区切り文字（タブ・セミコロン・コンマ・スペース・その他の 1 文字）か固定長（区切る位置を先頭からの文字数で指定）で切り分け、右の列へ入れます。「連続した区切り文字は 1 文字として扱う」、文字列の引用符（`"`・`'`・なし）、列のデータ形式（G/標準・文字列）、表示先を選べ、切り分けた結果をプレビューで確かめられます。G/標準では、セルに入力したときと同じに読みます（数値・日付・数式）。空でないセルに上書きするときは確認します。数式のセルは、値ではなく数式の文字を切り分けます（Excel と同じ） |
| シート | 見出しの右クリック（挿入…・削除・名前の変更・コピーを作成・シート見出しの色…）、見出しのダブルクリックで名前をその場で変更、右端の ＋ で挿入（シート名・コード名・見出しの色を 1 つのダイアログで指定）、左端の ☰ でシートの一覧から選んで表示 |
| データの入力規則 | データの「データの入力規則」（設定: すべての値・整数・小数点数・リスト・日付・時刻・文字列 (長さ指定)・ユーザー設定と、次の値の間などの条件・空白を無視する・ドロップダウン リスト、入力時メッセージ、エラー メッセージ（停止・注意・情報）、日本語入力。すべてクリア、同じ入力規則のすべてのセルに適用）。入力したセルを Excel と同じく確かめ、規則に合わない値は「再試行／キャンセル」「続けますか?」で聞きます（数式で書いた条件・ユーザー設定の規則・数式の入力は、書き込むときに確かめ、停止のスタイルだけ断ります）。▾ から「無効データのマーク」（赤い丸）と「入力規則マークのクリア」 |
| ウィンドウ枠の固定 | 表示の「ウィンドウ枠の固定」（アクティブセルの上と左・先頭行・先頭列・解除） |
| 表示の設定 | 表示の「標準」「改ページ プレビュー」「ページ レイアウト」（ステータス バーのズームの左のボタンでも）、「目盛線」「見出し」、ズーム（スライダー・Ctrl+ホイールなども）。Excel と同じくブックに保存し、元に戻すの対象にはしません。改ページ プレビューは印刷しない範囲を灰色に、ページを青い枠で囲み、自動の改ページを破線・手動の改ページを実線で、各ページの中央に「1 ページ」と表示します（ページの区切りは用紙・向き・余白・拡大縮小・ページ数に合わせる設定・印刷タイトルから計算します。A4・既定の余白で Excel 2021 と同じ位置になることを確認していますが、フォントや設定によっては 1 行・1 列ずれることがあります） |
| 印刷範囲・改ページ | ページ レイアウトの「印刷範囲」（印刷範囲の設定（選んだ範囲。複数の範囲も）・クリア）、「改ページ」（改ページの挿入（アクティブセルの上と左）・改ページの解除・すべての改ページを解除）。改ページ プレビューでは、改ページの線をドラッグして移動できます（Excel と同じく、動かした改ページは手動（実線）になり、通り越した手動の改ページは消えます。1 ページに収まらない位置まで下・右へ動かすと、収まるように拡大/縮小が小さくなります。印刷範囲の外へドラッグすると解除します。Esc で取り消し）。印刷範囲の青い枠の辺をドラッグすると、印刷範囲を変更します。横・縦のページ数に合わせて印刷しているシートでは、その向きの改ページは動かせません |
| ページ設定 | ページ レイアウトの「余白」（標準・広い・狭い・ユーザー設定の余白）、「印刷の向き」（縦・横）、「サイズ」（A4・A3・A5・B4・B5・レター・リーガル・はがき）、「印刷タイトル」、拡大縮小印刷の「横」「縦」（収めるページ数。自動のほうは必要なだけ）と「拡大/縮小」（10〜400%）、シートのオプションの枠線・見出しの「表示」「印刷」。グループの右下のボタン・各メニューの「…」・印刷プレビューの「ページ設定…」から、右側のパネルに「ページ設定」を開きます（4 つのタブ。値は変えたときにそのまま反映）: ページ（向き・拡大縮小・次のページ数に合わせて印刷・用紙サイズ・先頭ページ番号）、余白（上下左右・ヘッダー・フッターを cm で。ページ中央の水平・垂直）、ヘッダー/フッター（左側・中央部・右側。ページ番号 `&P`・ページ数 `&N`・日付 `&D`・時刻 `&T`・ファイル名 `&F`・シート名 `&A`・図 `&G` を挿入するボタン。奇数/偶数ページ別指定・先頭ページのみ別指定のときは、偶数ページ・先頭ページのものも並べて編集。ドキュメントに合わせて拡大/縮小・ページ余白に合わせて配置）、シート（印刷範囲・タイトル行・タイトル列・枠線・白黒印刷・簡易印刷・行列番号・コメントとメモ（なし・シートの末尾・画面表示イメージ）・セルのエラー（表示する・<空白>・--・#N/A）・ページの方向）。ページ レイアウト表示と印刷は、先頭ページ・偶数ページのヘッダー、ヘッダーの画像、簡易印刷（枠線と図形を印刷しない）、セルのエラーの印刷を反映し、シートの末尾に印刷するメモは最後のページに並べます（画面表示イメージのメモと、拡大/縮小・余白に合わせる配置は描画に反映しません）。Excel と同じくブックに保存します |
| ページ レイアウト表示 | 表示の「ページ レイアウト」は、シートを印刷される用紙ごとに並べて表示します（用紙・余白・拡大縮小・ヘッダーとフッター・印刷タイトル・枠線と見出しの印刷を反映します）。ヘッダーかフッターをクリックすると、ページ設定パネルのヘッダー/フッターを開きます。セルをクリックすると選択でき（Shift+クリックで範囲）、標準の表示と同じく、そのまま文字を打つ・ダブルクリックか F2 で編集する（数式の入力中にセルをクリックすると参照が入ります）・数式バーでの入力・リボンの書式・コピーと貼り付け・Delete が使えます |
| 保護 | 校閲の「シートの保護」（ホームの書式・シート見出しの右クリックからも。パスワードと、許可する操作）と「ブックの保護」（シート構成。パスワードは省略可で、入力すると確認のためにもう一度聞きます）。ブックを保護している間は、Excel と同じく、シートの挿入・削除・名前の変更・移動・コピー・非表示・再表示・見出しの色の変更を「ブックは保護されています。変更できません。」と断ります（セルの編集はできます）。保護している間は「ブックの保護」が押された状態になり、もう一度押すと（パスワードがあれば入力して）解除します |
| 印刷 | ページ レイアウトの「印刷プレビュー」（Ctrl+P。VS Code では Ctrl+P はエディターのキーなので、ボタンから）は、印刷されるページを 1 ページずつ表示します（◀ ▶・PageUp / PageDown・ホイールでページを移動）。「印刷」でブラウザーの印刷ダイアログを開きます（用紙のサイズと向きはページ設定のとおり）。VS Code のシートプレビューは印刷できないので、印刷するページを既定のブラウザーで開いて、そこで印刷します。ページの区切りは改ページ プレビューと同じ計算で、プリンターによって Excel と 1 行・1 列ずれることがあります |
| テーブル | 挿入の「テーブル」、Ctrl+T / Ctrl+L（範囲と、先頭行を見出しにするかを選ぶ。見出しが無ければ「列1」… の行を挿入します）。Excel のオートコレクトと同じく、テーブルのすぐ下の行・すぐ右の列に入力するとテーブルが広がり（集計列の数式は新しい行に続きます）、テーブルの列の空の行に数式を入力すると列全体に入ります（集計列）。数式の入力中にテーブルのセルをクリックすると構造化参照になります（同じ行のセルは `[@列]`、テーブルの外からは `テーブル1[@列]`、列のデータ全体は `テーブル1[列]`）。見出しの ▾ でテーブルの行を並べ替え・絞り込みます |
| ハイパーリンク | 挿入の「リンク」、Ctrl+K、右クリックの「リンク」（Web ページ・ファイル・メールか、ブック内のセル・名前。表示文字列とヒント）。右クリックの「リンクの編集」「リンクの削除」 |
| ふりがな | ホームのフォントの「ふりがなの表示/非表示」（亜。選択したセルのふりがなを文字の上に表示し、高さを設定していない行をその分だけ高くする）とその右のメニューの「ふりがなの編集」（Alt+Shift+↑。読みのある文字ごとか、文字列全体に 1 つの読みを入力する。MS-IME から読みを作ることはしない）・「ふりがなの設定」（ひらがな・全角カタカナ・半角カタカナ、配置、フォント（フォント名・サイズ・太字・斜体・下線（一重・二重・会計）・色）を 1 つのダイアログで） |
| メモ | 挿入の「メモ」、Shift+F2、右クリックの「新しいメモ」「メモの編集」「メモの削除」（Ctrl+Enter で確定） |
| コメント（スレッド形式） | 校閲の「新しいコメント」（Ctrl+Shift+F2、右クリックの「新しいコメント」）で、選んでいるセルの横に入力欄を出してコメントを付けます。コメントのあるセルを選ぶと、Microsoft 365 の Excel と同じく、セルの横にスレッドのカードを表示します（モーダレスなので、表示したままセルを操作できます）。カードでは、返信・「スレッドを解決する」/「スレッドをもう一度開く」・「スレッドの削除」と、各コメントの「編集」・返信の「削除」ができます（Ctrl+Enter で投稿、Esc で入力をやめる）。解決済みのスレッドにも返信できます（解決済みのままです）。校閲の「コメントの表示」は、シートのすべてのコメントを右のウィンドウに表示し（クリックでそのセルを選択。ここでも返信などができます）、「前のコメント」「次のコメント」は前後のコメントのセルを選びます。校閲の「削除」と右クリックの「コメントの削除」は、選んでいるセルのコメントを返信ごと削除します。コメントのあるセルは右上に紫の印（解決済みは灰色）が付き、マウスを置くとスレッド（作成者・日時・本文・返信）を表示します。作成者は、コンピューターのユーザー名です。メモのあるセルにはコメントを付けられず、コメントのあるセルにはメモを付けられません（Excel と同じ）。Microsoft 365 の Excel ではコメントとして、スレッドを扱えない Excel（2021 以前）では「[スレッド化されたコメント]…」というメモとして表示されます |
| 記号と特殊文字 | 挿入の「記号と特殊文字」（入力中のセルのカーソルの位置、入力中でなければアクティブセルの内容の後ろに入れて編集を始めます） |
| 図形・テキスト ボックス | 挿入の「図形」（線・四角形・基本図形・ブロック矢印・星・吹き出し）・「テキスト ボックス」を選び、シートをドラッグして描く（クリックで既定の大きさ。Shift で縦横を同じに。Esc で取り消し）。テキスト ボックスは描いた後に文字を入力する |
| 画像 | 挿入の「画像」（PNG・JPEG・GIF・BMP。アクティブセルの位置に入ります）、クリップボードの画像（スクリーンショットなど）の貼り付け（Ctrl+V） |
| 図形・画像・グラフの移動と削除 | クリックで選び、ドラッグで移動、周りのハンドルでサイズの変更（画像の角は縦横比を保つ）、黄色の調整ハンドルで図形の形の変更（角丸の大きさ・矢印の太さ・吹き出しの先など）、矢印キーで 1 ピクセル（Ctrl で 10）移動、Delete で削除。図形の文字は F2・Enter・ダブルクリック・右クリックの「テキストの編集…」 |
| グラフ | 挿入の「グラフ」から種類を選ぶと、選んでいるセル（セルが 1 つならその周りのデータ）のグラフを、表示している範囲の中央に挿入します（縦棒・横棒・折れ線・円・ドーナツ・面・散布図・レーダーの 25 種類。Excel のリボンで挿入したグラフと同じ形で書きます）。データの先頭行に文字があれば系列の名前、先頭列に文字か日付があれば項目名になり、データが横長なら行を系列にします（Excel と同じ）。グラフを選ぶと、図形の書式のタブに「グラフ」のグループが出ます: 「グラフの種類の変更」「データの選択」（セル範囲と、系列を行・列のどちらにするか）「グラフ タイトル」（なし・自動・入力）「凡例」（なし・右・上・左・下）。種類やデータを変えると、色・フォントなどの書式は新しいグラフのものに戻ります。3-D・株価・バブル・複合グラフなどは描画・移動・削除だけで、種類やデータは Excel で変更します |
| フォームコントロール | 挿入の「コントロール」でボタン・チェック ボックス・オプション ボタン・ラベル・グループ ボックス・リスト ボックス・コンボ ボックス・スピン ボタン・スクロール バーを選び、シートをドラッグして描く（クリックで既定の大きさ）。フォームコントロールと ActiveX コントロールは、フォームのデザイナーと同じくシステムの UI フォント（日本語の Windows 10 以降なら Yu Gothic UI）の 10pt で作る。図形と同じく、選んでドラッグで移動、ハンドルでサイズの変更、Delete で削除。右クリックの「コントロールの書式設定」で開く右のペイン（ダイアログではなく、フォームのデザイナーのプロパティと同じ形）で文字・オン／オフ・入力範囲・リンクするセル・選択している項目・現在値と範囲、F2 で文字。ActiveX コントロールも、同じく「コントロール」でコマンド ボタン・テキスト ボックスなど 10 種類を描け（名前は `CommandButton1` など。イベントはシートのファイルの `@on("CommandButton1.Click")` で受け取る）、移動・サイズの変更・削除と、右クリックの「プロパティ」のペインで Caption・Value・LinkedCell・ListFillRange・Min・Max・SmallChange・LargeChange など（挿入したものは、Excel 2021 で開いて表示・クリックを確認済み） |
| 図形の書式・回転・重なり順 | 選んでいる間に出る「図形の書式」タブ（図形の塗りつぶし・図形の枠線と太さ、前面へ移動・最前面へ移動・背面へ移動・最背面へ移動、オブジェクトの選択と表示、配置（左揃え・左右中央揃え・右揃え・上揃え・上下中央揃え・下揃え・左右に整列・上下に整列・枠線に合わせる（Alt を押しながらのドラッグでも））、回転: 右へ／左へ 90 度・上下反転・左右反転、サイズ: 高さと幅（cm）、コードの表示）。書式は右のペインにも出る（タブは文字・塗りつぶしと線・効果・サイズとプロパティ・コード。コードの「名前」でオブジェクトの名前を変えられる。文字にフォント・配置・余白、サイズとプロパティにサイズ・回転・位置関係と印刷・保護・コントロールの設定、コードにイベント）。上の丸いハンドルのドラッグ（Shift で 15° ずつ）・Alt+← / Alt+→ でも回転。右クリックにも重なり順と「回転」。Ctrl / Shift+クリック（オブジェクトの選択と表示の一覧でも）で複数選択し、まとめて移動（ドラッグ・矢印キー）・削除・書式・回転・重なり順・サイズの変更 |
| 連続データ（フィルハンドル） | 選択範囲の右下の ■ をドラッグ（数値・日付・「第1回」のような番号は続きを、数式は参照をずらして入力）。ダブルクリックで隣の列の下端まで |
| 元に戻す・やり直し | ホームの「元に戻す」「やり直し」、Ctrl+Z / Ctrl+Y（VS Code ではブックごとに 50 回分。Excel や同期がファイルを変えると、履歴は消えます） |
| 図形・コントロールのイベント | 図形・コントロールの右クリック、図形の書式タブの「コードの表示」・右のペインのイベント、ダブルクリック（既定のイベント）。イベントはシートのファイル（`objects/<コード名>.ras`）に書きます。VS Code ではプロジェクトのブックのときだけ使えます（[VS Code 拡張](vscode.md#シートプレビューでの編集)） |

行・列・セルを挿入・削除すると、Excel と同じく、全シートの数式・名前の定義・結合セル・条件付き書式・入力規則・フィルター・メモ・図形やグラフの位置とグラフの参照が付いていき、編集したセルに依存する数式は再計算されます。結合セルの一部だけを動かす挿入など、Excel が拒む操作は理由を表示して何も変えません。

VS Code だけの操作（実行モードでのイベントの確認、シートプレビューが受け取るショートカット、図形・コントロールのイベントの書き方）は [VS Code 拡張](vscode.md#シートプレビューでの編集) にあります。

## コマンドラインで編集する（ras book edit）

同じ編集をコマンドラインから行えます（AI エージェントがブックのデータを直すときにも使えます）。

### どれを使うか

| したいこと | 使うもの |
|---|---|
| セルの入力・クリア、行・列・セルの挿入と削除 | `--set` / `--clear` / `--insert` / `--delete`（`--op` の `set`・`clear`・`insert`・`delete` と同じ編集。手で打つならフラグが短い） |
| そのほかの編集（書式・列の幅と行の高さ・自動調整・並べ替え・図形など） | `--op`（下の表）。たくさんの編集はファイルにまとめて `--ops-file` |
| プロジェクトのブックのシートの追加・複製・削除・名前の変更 | `ras sheet add` / `copy` / `remove` / `rename`。`objects/` のシートのファイルも一緒に作る・消す・名前を変える |
| テスト用のブックなど、`objects/` にファイルの無いブックのシートの追加・複製・削除・名前の変更 | `--op` の `sheet`（ブックだけを変える。プロジェクトのブックに使うと警告が出る） |
| Excel なしでの実行・テストの中での編集 | プログラムから Excel 互換レイヤー（`Range.value`・`Range.autoFit` など）。入力用のブックをまとめて作るなら `ras book samples` |

フラグと `--op` を一緒に指定すると、フラグの編集（`--set` → `--clear` → `--insert` → `--delete`）が先、`--op` が後で、1 回で書き込みます。できる操作の入口ごとの対応は [ブックの操作の対応表](../../book-operations.md) にあります。

### セルの入力・クリア・挿入・削除

```sh
ras book edit Book.xlsm --sheet Sheet1 --set B2=100 --set "C2==B2*2"   # セルに入力する（数式・日付も Excel の入力と同じに読みます）
ras book edit Book.xlsm --sheet Sheet1 --clear A1:C3                    # 数式と値をクリアする
ras book edit Book.xlsm --sheet Sheet1 --insert 3:4                     # 行を挿入する（B:C は列、B2:C3 はセル。--shift right で右へ動かす）
ras book edit Book.xlsm --sheet Sheet1 --delete B:B                     # 列を削除する
ras book edit Book.xlsm --set A1=x -o build/edited.xlsm                 # 別のファイルに書く（元のブックは変えない）
```

### --op の操作

`--op` には、編集を JSON で書きます（1 つの編集か、その配列。`--op` は複数指定できます。ファイルから読むときは `--ops-file <ファイル>`、`-` で標準入力）。`"op"` に書ける操作は次のとおりです。

| 分類 | 操作 |
|---|---|
| セル | `set`（入力）・`values`（行ごとの値の貼り付け）・`clear`・`insert` / `delete`・`copy`・`move`・`fill`・`autofill`・`pasteSpecial`・`phonetic`（ふりがなの表示・編集・設定） |
| 書式 | `format`・`clearFormats`・`merge` / `unmerge`・`conditional`・`conditionalRules` |
| 行と列 | `size`・`fit`・`hide`・`freeze`・`split`（分割）・`group` / `ungroup`・`outline`（アウトライン） |
| データ | `sort`・`filter`・`filterBy`・`advancedFilter`・`showAll`・`removeDuplicates`・`textToColumns`（区切り位置）・`table`・`validation`・`validate`・`name`（名前の定義） |
| リンク・メモ | `link`・`note`・`comment`（スレッド形式のコメント）・`externalLink`（ほかのブックへのリンクの解除・変更・更新） |
| 図形・画像・コントロール・グラフ | `shape`・`picture`・`chart`（グラフ）・`object`・`control`・`activeX`・`macro`（マクロの登録） |
| シート | `sheet`（`add` / `copy` / `remove` / `rename`）・`tabColor`・`sheetVisible`・`moveSheet`・`protect`・`protectWorkbook`（ブックの保護）・`standardWidth`・`view`（表示）・`printArea`・`pageSetup`（ページ設定）・`pageBreak` |

例:

```sh
ras book edit Book.xlsm --op '{"op":"copy","sheet":"Sheet1","from":"A1:B2","to":"D1"}'   # JSON で指定する編集（copy / move / fill / values など）
ras book edit Book.xlsm --op '{"op":"format","sheet":"Sheet1","range":"A1:D1","set":{"bold":true,"fill":"#DDEEFF","border":"all"}}'   # 書式
ras book edit Book.xlsm --op '{"op":"sort","sheet":"Sheet1","range":"A1","by":"B","desc":true}'    # 並べ替え（filter / filterBy / size / hide / merge / autofill も同様）
ras book edit Book.xlsm --op '{"op":"freeze","sheet":"Sheet1","at":"B2"}'    # ウィンドウ枠の固定（1 行目と A 列。"off":true で解除）
ras book edit Book.xlsm --op '{"op":"split","sheet":"Sheet1","at":"C4"}'    # ウィンドウの分割（表示している左上から 3 行と 2 列。"off":true で解除）
ras book edit Book.xlsm --op '{"op":"externalLink","action":"break","link":"元.xlsx"}'   # ほかのブックへのリンクの解除（"change" と "to" で変更、"update" で値の更新）
ras book edit Book.xlsm --op '{"op":"table","sheet":"Sheet1","range":"A1:D20"}'    # テーブルにする（"header":false で見出しの行を挿入、"name" で名前）
ras book edit Book.xlsm --op '{"op":"link","sheet":"Sheet1","range":"B2","url":"https://example.com"}'   # ハイパーリンク（"to":"Sheet2!A1" でブック内、"off":true で削除）
ras book edit Book.xlsm --op '{"op":"note","sheet":"Sheet1","at":"B2","text":"確認済み"}'   # メモ（"off":true で削除）
ras book edit Book.xlsm --op '{"op":"phonetic","sheet":"Sheet1","range":"A2","readings":[{"start":1,"length":3,"text":"とうきょうと"}],"visible":true}'   # ふりがな（"readings": 文字の位置（1 から）・文字数・読み。"reading" で文字列全体に 1 つ、"" で削除。セル 1 つだけ。"visible": ふりがなの表示、"kind": hiragana / katakana / halfwidthKatakana、"alignment": noControl / left / center / distributed、"font": {"name","size","bold","italic","underline","color"}（変える項目だけ。"underline": true / false か none / single / double / singleAccounting / doubleAccounting、"color": null で自動）は範囲に）
ras book edit Book.xlsm --op '{"op":"comment","sheet":"Sheet1","range":"B2","text":"金額を確認してください"}'   # スレッド形式のコメント（"text": 新しいコメント（コメントのあるセルでは本文の書き換え）、"reply": 返信、"resolved": true / false（解決・もう一度開く）、"off": true（スレッドの削除）。"replyIndex": 2 を付けると 2 番目の返信の書き換え・削除。"author"（省略するとコンピューターのユーザー名）・"date"（省略すると現在の日時。UTC の "2026-12-06T01:02:03.00"）・"mentions": ["佐藤 花子"]（本文の "@佐藤 花子" をメンションにする））
ras book edit Book.xlsm --op '{"op":"conditional","sheet":"Sheet1","range":"D2:D20","type":"cellIs","operator":"greaterThan","values":["1000"],"format":{"color":"#9C0006","fill":"#FFC7CE"}}'   # 条件付き書式（dataBar・colorScale・iconSet・expression なども。iconSet の "customIcons": [["NoIcons",0],["3Stars",2],["3Arrows",2]] でアイコンを 1 つずつ選ぶ。"clear":true でルールのクリア。conditionalRules で並べ替え・削除・編集）
ras book edit Book.xlsm --op '{"op":"validation","sheet":"Sheet1","range":"C2:C20","type":"whole","operator":"between","formula1":"1","formula2":"100","error":"1〜100 を入力してください"}'   # 入力規則（list・date・custom なども。"formula1":"\"赤,青\"" でリストの値、"clear":true でクリア。{"op":"validate","range":"C2"} を入力の後に置くと、規則に合わない値で編集を止める）
ras book edit Book.xlsm --op '{"op":"shape","sheet":"Sheet1","shape":"roundRect","at":"B2","width":120,"height":40,"text":"集計"}'   # 図形（"range":"B2:D4" で範囲に重ねる。textBox・line・arrow なども）
ras book edit Book.xlsm --op '{"op":"picture","sheet":"Sheet1","file":"logo.png","at":"F2","width":200}'   # 画像（"data" に base64 でも。大きさを省略すると画像の大きさ）
ras book edit Book.xlsm --op '{"op":"chart","sheet":"Sheet1","type":"column","source":"A1:D5","at":"F2","title":"月別の売上"}'   # グラフ（"type": column / columnStacked / bar / line / lineMarkers / pie / doughnut / area / scatter / radar など 25 種類。"source" の先頭行・先頭列が系列の名前・項目名。"plotBy": rows / columns、"legend": bottom / top / left / right / false、"title": 文字列 / true（自動）/ false、"width"・"height"（省略すると 480 × 288 ピクセル）、"name"）
ras book edit Book.xlsm --op '{"op":"chart","sheet":"Sheet1","chart":"グラフ 1","type":"line","source":"A1:D9"}'   # グラフの変更（"chart" にグラフの名前。指定したものだけ変わる。"series": [{"name":"Sheet1!$B$1","categories":"Sheet1!$A$2:$A$5","values":"Sheet1!$B$2:$B$5"}] で系列を直接指定。移動・サイズ・削除・名前の変更は object）
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","name":"図 2","at":"H2"}'   # 図形・画像・グラフの移動（"width"・"height" でサイズ、"text" で図形の文字、"delete":true で削除）
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","name":"正方形/長方形 2","rename":"見出しの枠"}'   # 図形・画像・グラフ・コントロールの名前の変更（ActiveX コントロールは VBA の名前になるので、@on("名前.イベント") も直す）
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","find":{"text":"No.3","in":"A1:H40"},"text":"No.4"}'   # 名前の同じ図形を文字・位置で選ぶ（"at": 左上のセル、"nth": 何個目か）
ras book edit Book.xlsm --op '{"op":"duplicate","sheet":"Sheet1","name":"線吹き出し 2 (枠付き) 117","at":"F20"}'   # 図形・画像の複製（位置を省くと 12 ポイント右下。"find" でも選べる。"rename" で名前）
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","name":"楕円 1","fill":"#FF0000","line":null,"rotation":30,"order":"front"}'   # 塗りつぶし・線（"lineWidth" で太さ）・回転（"flipH"・"flipV" で反転）・文字の配置（"textAnchor": t / ctr / b、"textWrap"、"inset": {"left": 0} など。ポイント。はみ出しは "textOverflow"、サイズの調整は "textAutoFit"）・効果（"shadow": {"angle": 45, "distance": 3}、"glow": {"color": "#FFC000", "size": 8}、"reflection": {"size": 35}、"softEdge": 5（ぼかし）、"bevel": {"type": "circle", "width": 6, "height": 6}（3-D の面取り）。null でなし）・グラデーション（"gradient": {"stops": [[0, "#FFFFFF"], [100, "#4472C4"]], "angle": 90}。"path": "circle" で中心から）・線の種類（"lineDash": sysDot / dash など）・文字の書式（"font": {"name": "メイリオ", "size": 14, "bold": true, "color": "#C00000"}）・プロパティ（"placement": twoCell / oneCell / absolute、"print"、"locked"、"lockText"）・調整値（"adjust": {"adj": 25000}）・重なり順（front / forward / backward / back）
ras book edit Book.xlsm --op '{"op":"control","sheet":"Sheet1","control":"button","at":"B2","text":"集計","macro":"Module1.run"}'   # フォームコントロール（checkBox・listBox など。"link" でリンクするセル、"items" でリストの範囲）
ras book edit Book.xlsm --op '{"op":"activeX","sheet":"Sheet1","control":"commandButton","at":"B4"}'   # ActiveX コントロール（textBox・comboBox など。名前は CommandButton1 など、"name" で指定もできる）
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","shape":1025,"at":"D2"}'   # フォームコントロールの移動（"delete":true で削除。名前でも指定できる）
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","name":"チェック 2","text":"確認済み","link":"$C$2","checked":true}'   # 文字・リンクするセル・状態（"items"、"selected"、"value"・"min"・"max"・"step"・"page" も。リンクするセルにも入力する。ActiveX コントロールも同じ）
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","name":"CommandButton1","font":{"name":"游ゴシック","size":11,"bold":true},"foreColor":"#C00000","backColor":"#FFF2CC"}'   # ActiveX コントロールのプロパティ（"backStyle": opaque / transparent、"enabled"、"wordWrap"、"autoSize"、"placement"・"print"・"locked"・"altText" も。色の null は既定の色）
ras book edit Book.xlsm --op '{"op":"object","sheet":"Sheet1","name":"Button 1","font":{"size":12,"bold":true},"foreColor":"#0070C0","textAlign":"center","textVAlign":"center","inset":{"left":3.6}}'   # フォームコントロールのボタンのフォント・配置・余白（"insetAuto": true で自動。"lockText"・"placement"・"print"・"locked"・"altText" はすべてのフォームコントロールで）
ras book edit Book.xlsm --op '{"op":"sort","sheet":"Sheet1","range":"A1","keys":[{"by":"C"},{"by":"D","desc":true}]}'    # 複数の列で並べ替える
ras book edit Book.xlsm --op '{"op":"sort","sheet":"Sheet1","range":"A1","keys":[{"by":"B","fillColor":"#FFFF00"},{"by":"C","icon":{"set":"3Arrows","index":1},"desc":true}]}'    # 黄色のセルを上に、アイコン 1 のセルを下に
ras book edit Book.xlsm --op '{"op":"filterBy","sheet":"Sheet1","column":"D","criteria":[[">=","100"],["<","500"]]}'   # 数値フィルター（"top":10 でトップテン。"fillColor":"#FFFF00" / "none" でセルの色、"fontColor":"#FF0000" / "auto" でフォントの色、"icon":{"set":"3TrafficLights1","index":1} / "none" で条件付き書式のアイコン（値の小さいほうから 1）で絞り込む）
ras book edit Book.xlsm --op '{"op":"removeDuplicates","sheet":"Sheet1","range":"A1","columns":["A","C"]}'   # 重複の削除（A 列と C 列が前の行と同じ行を削除。"header" で先頭行を見出しにするか。省略すると推測）
ras book edit Book.xlsm --op '{"op":"textToColumns","sheet":"Sheet1","range":"A2:A50","comma":true}'   # 区切り位置（1 列の文字をコンマで切り分けて右の列へ。"tab"・"semicolon"・"space"・"other":"|"、"consecutive"（連続した区切り文字を 1 つに）、"qualifier": "\"" / "'" / "none"、"fixedWidth":[3,8]（固定長。区切る位置）、"formats":["general","text","skip","ymd"]（列ごとの形式。日付は年月日の並び）、"to":"C2"（表示先））
ras book edit Book.xlsm --op '{"op":"advancedFilter","sheet":"Sheet1","range":"A1:D20","criteria":"F1:G2"}'   # フィルター オプション（検索条件範囲の条件で絞り込む。"copyTo":"Sheet2!A1" で抽出、"unique":true で重複を無視。{"op":"showAll"} で再表示）
ras book edit Book.xlsm --op '{"op":"view","sheet":"Sheet1","view":"pageBreakPreview","zoom":70,"gridlines":false,"headings":false}'   # 表示の設定（"view": normal / pageBreakPreview / pageLayout）
ras book edit Book.xlsm --op '{"op":"printArea","sheet":"Sheet1","range":"A1:H40"}'   # 印刷範囲（"A1:H40 J1:K5" で複数、"off":true でクリア）
ras book edit Book.xlsm --op '{"op":"pageSetup","sheet":"Sheet1","orientation":"landscape","paperSize":"a4","fitToPages":{"wide":1,"tall":0},"margins":"narrow","header":{"center":"&A"},"footer":{"right":"&P / &N"},"titleRows":"1:2"}'   # ページ設定（指定したものだけ変わる。"orientation": portrait / landscape、"paperSize": a4 / a3 / a5 / b4 / b5 / letter / legal / hagaki か XlPaperSize の番号、"scale": 10〜400（%）か "fitToPages": {"wide":横のページ数,"tall":縦のページ数}（0 は自動。false で解除）、"margins": normal / wide / narrow か {"left":1.8,"right":1.8,"top":1.9,"bottom":1.9,"header":0.8,"footer":0.8}（cm。"unit":"mm" / "in" / "pt" も）、"centerHorizontally"・"centerVertically"、"header"・"footer": {"left":…,"center":…,"right":…}（&P ページ番号・&N ページ数・&D 日付・&T 時刻・&F ファイル名・&A シート名。false で消す）、"titleRows":"1:2"・"titleColumns":"A:B"（false で解除）、"printGridlines"・"printHeadings"・"blackAndWhite"、"order": downThenOver / overThenDown、"firstPageNumber": 番号 / "auto"）
ras book edit Book.xlsm --op '{"op":"pageSetup","sheet":"Sheet1","draft":true,"printComments":"atEnd","printErrors":"dash","differentFirst":true,"firstHeader":{"center":"表紙"},"pictures":{"leftHeader":{"file":"logo.png","height":30}}}'   # 簡易印刷・メモ（none / atEnd / asDisplayed）・セルのエラー（displayed / blank / dash / NA）・先頭ページのみ別指定（"differentOddEven" と "evenHeader" などで偶数ページ。"scaleWithDoc"・"alignWithMargins" も）・ヘッダーとフッターの画像（leftHeader・centerFooter・firstRightHeader・evenLeftFooter などに "file" か "data"（base64）、"width" / "height"（ポイント）。その部分の文字列に &G を足す。false で外す）
ras book edit Book.xlsm --op '{"op":"protectWorkbook","password":"secret"}'   # ブックの保護（シート構成。"password" は省略可。{"op":"protectWorkbook","on":false,"password":"secret"} で解除（パスワードが違えばエラー）。`ras book edit` 自身は、保護しているブックでもシートを変える編集を断りません）
ras book edit Book.xlsm --op '{"op":"pageBreak","sheet":"Sheet1","at":"A21"}'   # 改ページ（セルの上と左。"off":true で解除、"reset":true ですべて解除。{"op":"pageBreak","move":"row","from":"A40","to":"A30"} で、40 行目から始まるページの改ページを 30 行目へ移動（列は "move":"column" と "I1" などのセル。"to" の代わりに "off":true で範囲の外へ））
ras book edit Book.xlsm --op '{"op":"fit","sheet":"Sheet1","range":"A:D"}'   # 列の幅の自動調整（"3:10" で行の高さ。"range":"A1:D20","columns":true でそのセルだけに合わせる。文字の幅はフォントの名前と大きさから見積もる）
ras book edit Book.xlsm --op '{"op":"group","sheet":"Sheet1","range":"2:9"}'   # 行のグループ化（"B:D" で列。重ねると 1 レベル深くなる。8 レベルまで。{"op":"ungroup",…} で解除）
ras book edit Book.xlsm --op '{"op":"outline","sheet":"Sheet1","range":"10:10","show":false}'   # 詳細を表示しない（集計行・集計列か、グループの中の行・列を 1 つ指定。"show":true で表示）
ras book edit Book.xlsm --op '{"op":"outline","sheet":"Sheet1","rowLevels":2,"columnLevels":1}'   # レベル 2 までの行・レベル 1 までの列を表示（アウトラインの 1 2 3 のボタン。片方だけでもよい）
ras book edit Book.xlsm --op '{"op":"outline","sheet":"Sheet1","clear":true}'   # アウトラインのクリア（"range":"A5:C9" でその行と列だけ）。ほかに "range":"3:5","level":2（レベルを直接指定。1 はグループなし）、"summaryBelow":false / "summaryRight":false（集計行を上・集計列を左に）
```

## 書き込みの仕組みと制限

- ファイルは、変わったセルだけを元のブックの XML に書き戻します。VBA プロジェクト（署名も）、図形・画像・コントロール、スタイル、変更のないシートは、元のバイト列のまま残ります（図形・画像を挿入・移動・削除したときは、シートの描画のパートと画像のパートだけを書き換えます）。VBA の関数を呼ぶ数式など、Excel なしでは計算できない数式も、数式のまま保ちます。
- 書き込む前に、書き換えたファイルを読み戻してセルが編集の結果と一致することを確かめます。プロジェクトのブックは、前のファイルを `build/backup/` に残します。
- Excel で開いているブックは書き換えません（エラーになります。Excel で閉じてから行ってください）。
- テーブルの列をまたぐ列の挿入・削除と、ピボットテーブルのあるシートでの挿入・削除は、ファイルの書き換えでは行えません（Excel で行ってください）。
- 新しい書式は、元のスタイル（`xl/styles.xml`）の末尾に足します。既存の書式の番号は変わりません。
- ユーザー設定リストによる並べ替え、図形の影（外側）・光彩・反射・ぼかし・3-D の面取りのほかの効果（内側の影など）、3-D・株価・複合などのグラフの挿入は、まだ行えません。`ras book view` が作る HTML（ブラウザーで開くもの）は読み取り専用です。グリッド・`ras book edit`・Excel 互換レイヤー（`ras run`・`ras test` のプログラム）のそれぞれでできる操作は、[ブックの操作の対応表](../../book-operations.md) にまとめています。
