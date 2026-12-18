# ブックの操作の対応表

Excel を使わずにブックを操作する入口は 3 つあります。同じ操作がそれぞれでできるかを並べ、揃っていないところをまとめます。作業にすると決めたものは [ROADMAP](ROADMAP.md) に載せます。

| 入口 | 使う人 | 仕組み |
|---|---|---|
| シートプレビュー（VS Code のパネル・プレイグラウンドの「ブック」タブ） | 人間 | 操作を下の `--op` と同じ編集にして、ブックのファイルに書き戻す（[ブックを編集する](site/guide/book-edit.md)） |
| CLI（`ras book edit`・`ras sheet`・`ras book dump` / `diff` / `view`） | AI・スクリプト | `--op` の JSON（`ras book samples` のレシピの `edits` も同じ）。`crates/ras-workbook/src/patch.rs` の `Op` |
| Excel 互換レイヤー（`ras run`・`ras test`・Excel なしのデバッグ実行） | RAS のプログラム | Excel のオブジェクト モデル（`Range`・`Worksheet` など）。メンバーごとの一覧は [Excel 互換レイヤーの対応状況](standin-members.md) |

シートプレビューと `ras book edit` は同じ編集（`Op`）を通るので、**編集できる内容は原則として同じ**です。違いが出るのは、(1) シートプレビューの画面だけにある操作、(2) 互換レイヤーにメンバーが無い操作、(3) 互換レイヤーにだけある操作、の 3 つです。

記号: ✓ できる / △ 一部 / ✗ できない / — 対象外（その入口には意味がない）。

## 編集

### セル

| 操作 | シートプレビュー | `ras book edit` | Excel 互換レイヤー |
|---|---|---|---|
| 入力（値・数式） | ✓ | ✓ `--set`・`set`・`values` | ✓ `Range.value` / `formula` |
| クリア | ✓ Delete | ✓ `--clear`・`clear` | ✓ `clearContents` |
| 行・列・セルの挿入と削除 | ✓ | ✓ `--insert`・`--delete`・`insert` / `delete` | ✓ `Range.insert` / `delete` |
| コピー・移動 | ✓ | ✓ `copy`・`move` | ✓ `Range.copy` / `cut`・`Worksheet.paste` |
| 形式を選択して貼り付け | ✓ | ✓ `pasteSpecial` | ✓ `pasteSpecial` |
| 下・右へコピー | ✓ Ctrl+D / Ctrl+R | ✓ `fill` | ✓ `fillDown` / `fillRight` / `fillUp` / `fillLeft` |
| 連続データ（フィルハンドル） | ✓ | ✓ `autofill` | ✓ `Range.autoFill`（`xlFillDefault`・`xlFillCopy`・`xlFillSeries`） |
| セルの中の文字ごとの書式 | ✓ | △ `set` の `runs` | ✓ `Range.characters`（`font`・`text`・`insert`・`delete`） |
| 検索 | ✓ Ctrl+F | ✓ `ras book grep` | ✓ `Range.find` / `findNext` |
| 置換 | ✓ Ctrl+H | ✗ | ✓ `Range.replace`（書式の置換は ✗） |
| 重複の削除 | ✓ | ✓ `removeDuplicates` | ✓ `removeDuplicates` |
| 区切り位置 | ✓ データ → 区切り位置（区切り文字・固定長、引用符、G/標準・文字列、表示先、プレビュー） | ✓ `textToColumns` | ✓ `Range.textToColumns`（`fieldInfo` の列ごとの形式・日付の並び・削除を含む） |
| ふりがなの表示・編集・設定 | ✓ ホーム → ふりがなの表示/非表示（亜）とそのメニューのふりがなの編集（Alt+Shift+↑）・ふりがなの設定（種類・配置・フォント）。読みは入力する | ✓ `phonetic` | ✓ `Range.Phonetic`（`visible`・`characterType`・`alignment`・`font`）・`Phonetics`（`add`・`delete`）・`setPhonetic`（読みを MS-IME から作る。Windows だけ） |

### 書式

| 操作 | シートプレビュー | `ras book edit` | Excel 互換レイヤー |
|---|---|---|---|
| フォント・塗りつぶし・罫線・配置・表示形式・保護（ロック） | ✓ | ✓ `format` | ✓ `Font`・`Interior`・`Borders`・`numberFormat` など（テーマの色・濃淡は保存しない） |
| 書式のクリア | ✓ | ✓ `clearFormats` | ✓ `clearFormats` |
| 結合・結合の解除 | ✓ | ✓ `merge` / `unmerge` | ✓ `merge` / `unMerge` |
| 条件付き書式の作成・編集 | ✓ | ✓ `conditional`・`conditionalRules` | △ `formatConditions.add`（セルの値・数式の規則）/ `delete`、塗りつぶし・フォント・表示形式（カラー スケールなどの追加は ✗）。結果を読む `displayFormat` は ✓ |

### 行と列

| 操作 | シートプレビュー | `ras book edit` | Excel 互換レイヤー |
|---|---|---|---|
| 列の幅・行の高さ | ✓ | ✓ `size` | ✓ `columnWidth` / `rowHeight` |
| 自動調整 | ✓ | ✓ `fit` の `range`（文字の幅をフォントの名前と大きさから見積もる。グリッドはブラウザーで測る） | ✓ `autoFit`（`fit` と同じ見積もり） |
| 非表示・再表示 | ✓ | ✓ `hide` | ✓ `hidden` |
| 既定の幅 | ✓ | ✓ `standardWidth` | ✓ `standardWidth` |
| ウィンドウ枠の固定 | ✓ | ✓ `freeze` | ✓ `Window.freezePanes` |
| ウィンドウの分割（固定しない） | ✓ 表示 → 分割（グリッドは分割して表示しない） | ✓ `split` | ✓ `Window.split` / `splitRow` / `splitColumn` / `splitVertical` / `splitHorizontal` |
| グループ化・アウトライン | ✓ データ → アウトライン（グループ化・グループ解除・詳細データの表示と非表示・アウトラインのクリア・設定）、行番号の左と列見出しの上のボタン（1 2 3・＋・−） | ✓ `group` / `ungroup`・`outline` | ✓ `Range.group` / `ungroup` / `outlineLevel` / `showDetail` / `clearOutline`・`Worksheet.outline`（`showLevels`・`summaryRow` / `summaryColumn`）。自動アウトライン（`autoOutline`）・小計（`subtotal`）は ✗ |

### データ

| 操作 | シートプレビュー | `ras book edit` | Excel 互換レイヤー |
|---|---|---|---|
| 並べ替え（複数キー） | ✓ | ✓ `sort` | ✓ `Range.sort`・`Worksheet.sort` |
| フィルター（値・条件・トップテン） | ✓ | ✓ `filter`・`filterBy` | ✓ `autoFilter`・`showAllData` |
| テーブルのフィルター（見出しのボタン。値・条件・トップテン） | ✓ テーブルの見出しの ▾（並べ替えも） | ✓ `filterBy` の `table` | ✗（`ListObject.Range.AutoFilter` は無い。`ShowAllData` での解除は ✓） |
| 色・アイコンでの絞り込み | ✓ 見出しの ▾ → 色フィルター（セルの色・フォントの色・セルのアイコン。条件付き書式が表示する色とアイコンを含む） | ✓ `filterBy` の `fillColor`・`fontColor`・`icon` | ✓ `autoFilter` の `xlFilterCellColor`・`xlFilterFontColor`・`xlFilterNoFill`・`xlFilterAutomaticFontColor`・`xlFilterIcon`・`xlFilterNoIcon`（`Workbook.iconSets`）。ブックに保存する |
| 色・アイコンでの並べ替え | ✓ 見出しの ▾ → 色で並べ替え、右クリック → 選択したセルの色（フォントの色・アイコン）を上に表示、並べ替えのダイアログの並べ替えのキー（セルの色・フォントの色・条件付き書式のアイコン。上・下） | ✓ `sort` のキーの `fillColor`・`fontColor`・`icon`（`desc` で下に置く） | ✓ `Worksheet.sort.sortFields.add` の `xlSortOnCellColor`・`xlSortOnFontColor`・`xlSortOnIcon`、`SortField.sortOnValue`・`setIcon` |
| フィルターオプション | ✓ | ✓ `advancedFilter`・`showAll` | ✓ `advancedFilter`・`showAllData` |
| テーブルの作成 | ✓ Ctrl+T | ✓ `table` | ✗ `listObjects.add`（読むのは ✓） |
| テーブルのサイズ変更・自動拡張・集計列 | ✓ すぐ下の行・すぐ右の列への入力で広がる、空の列への数式で集計列 | ✓ `tableResize`（集計列は新しい行に続く） | ✗ `ListObject.resize` |
| 構造化参照の入力 | ✓ 数式の入力中のクリック（`[@列]`・`テーブル[@列]`・`テーブル[列]`） | ―（数式の文字列で書く） | ―（計算は ✓） |
| 入力規則の作成・編集 | ✓ | ✓ `validation`・`validate` | ✓ `Range.validation`（`add`・`modify`・`delete`・プロパティ） |
| 名前の定義 | ✓ | ✓ `name` | ✓ `Names.add`・`Name.delete`（コメントは ✗） |
| ピボットテーブル（作成・フィールドの配置・集計の方法・表示形式・表示する項目・並べ替え・小計・総計・レイアウト・スタイル・更新・削除） | ✓ 挿入 → ピボットテーブル、「ピボットテーブルのフィールド」のパネル（エリアへのドラッグ・▾ のメニュー）、右クリックの更新・削除 | ✓ `pivot`・`pivotEdit`・`pivotRefresh`・`pivotDelete` | ✓ `PivotCaches.Create`・`PivotCache.CreatePivotTable`・`PivotTables.Add`・`PivotTable`（`PivotFields`・`AddDataField`・`AddFields`・`RefreshTable`・`ClearTable`・`TableRange1`・`RowAxisLayout`・`TableStyle2` など）・`PivotField`（`Orientation`・`Function`・`NumberFormat`・`PivotItems` など）・`Range.PivotTable`・`Workbook.RefreshAll` |
| 小計（データ → 小計） | ✗ | ✗ | ✗ |

### リンク・メモ

| 操作 | シートプレビュー | `ras book edit` | Excel 互換レイヤー |
|---|---|---|---|
| ハイパーリンクの追加・編集・削除 | ✓ | ✓ `link` | ✓ `Hyperlinks.add` / `delete` |
| メモの追加・編集・削除 | ✓ | ✓ `note` | ✓ `addComment`・`Comment.text` / `delete` |
| スレッド形式のコメント（コメント・返信・解決・編集・削除） | ✓ 校閲 → 新しいコメント（Ctrl+Shift+F2）・削除・前のコメント・次のコメント・コメントの表示（すべてのコメントを右のウィンドウに）、右クリック。セルを選ぶとセルの横にスレッドのカード（解決済みにも返信できる）。セルの右上に紫の印、マウスを置くとスレッドを表示。本文に @ を打つとブックの人の一覧からメンションを選べる | ✓ `comment`（`mentions`） | ✓ `Range.addCommentThreaded`・`commentThreaded`・`Worksheet.commentsThreaded`・`CommentThreaded`（`text`・`addReply`・`replies`・`resolved`・`author`・`date`・`delete`）。Microsoft 365 の仕様に合わせている（Excel 2021 の VBA には無い） |

### 図形・画像・コントロール

| 操作 | シートプレビュー | `ras book edit` | Excel 互換レイヤー |
|---|---|---|---|
| 図形・テキスト ボックス・線の挿入 | ✓ | ✓ `shape` | ✓ `Shapes.addShape` / `addTextbox` / `addLine` |
| 画像の挿入 | ✓ | ✓ `picture` | ✓ `Shapes.addPicture` |
| フォームコントロールの挿入 | ✓ | ✓ `control` | ✓ `Shapes.addFormControl` |
| ActiveX コントロールの挿入 | ✓ | ✓ `activeX` | ✓ `OLEObjects.add` |
| 移動・サイズの変更・削除 | ✓ | ✓ `object` | ✓ `Shape.left` / `top` / `width` / `height` / `delete`・`OLEObject.delete` |
| 図形の文字・塗りつぶし・線 | ✓ | ✓ `object` | ✓ `textFrame`・`fill`・`line` |
| 回転・重なり順・位置関係・代替テキスト | ✓ | ✓ `object` | ✓ `rotation`・`zOrder`・`placement`。`alternativeText` は ✗、反転は読むだけ |
| 影・光彩・反射 | ✓ | ✓ `object` | ✗ |
| コントロールの値・リンクするセル・入力範囲 | ✓ | ✓ `object` | ✓ `ControlFormat`・`OLEObject` |
| マクロの登録 | ✓ | ✓ `macro` | ✓ `Shape.onAction` |
| 図形の複製、文字・位置で図形を選ぶ | ✗ | ✓ `duplicate`・`object` などの `find` | ✗ `Shape.duplicate` |
| グラフの挿入・変更（種類・データ・タイトル・凡例） | ✓ 挿入 → グラフ、図形の書式 → グラフ（グラフの種類の変更・データの選択・グラフ タイトル・凡例） | ✓ `chart` | ✓ `ChartObjects.add`・`Shapes.addChart2` / `addChart`・`Chart`（`chartType`・`setSourceData`・`hasTitle` / `chartTitle`・`hasLegend` / `legend`・`seriesCollection`）。ブックに保存する。集合縦棒・折れ線・円・散布図など 25 種類（3-D・株価・複合グラフなどは ✗） |
| 図形・コントロールの名前の変更 | ✓ 右のペインの「コード」の名前 | ✓ `object` の `rename` | ✓ `Shape.name` |

### シート・ブック

| 操作 | シートプレビュー | `ras book edit` | Excel 互換レイヤー |
|---|---|---|---|
| シートの追加・複製・削除・名前の変更 | ✓ | ✓ `sheet`（プロジェクトのブックは `ras sheet` で `objects/` のファイルも一緒に変える） | ✓ `Sheets.add`・`Worksheet.copy` / `delete` / `name`（別のブック・新しいブックへのコピーも。ほかのシートへの参照は Excel と同じく外部参照になる）、`Sheets(Array(...)).copy` / `delete` |
| シートの移動 | ✓ | ✓ `moveSheet` | ✓ `Worksheet.move`（別のブック・新しいブックへも。参照は外部参照になる）、`Sheets(Array(...)).move` |
| シート見出しの色 | ✓ | ✓ `tabColor` | ✓ `Worksheet.tab` |
| シートの非表示・再表示 | ✓ | ✓ `sheetVisible` | ✓ `Worksheet.visible` |
| シートの保護 | ✓ | ✓ `protect` | ✓ `protect` / `unprotect` |
| ブックの保護（シート構成） | ✓ 校閲 → ブックの保護（パスワード。保護している間は、シートの追加・削除・名前の変更・移動・コピー・非表示・再表示・見出しの色を断る） | ✓ `protectWorkbook` | ✓ `Workbook.protect` / `unprotect`・`protectStructure`（保護している間は、シートを変える操作がエラー 1004。保存する） |
| 計算方法の設定（ブック全体） | ✓ シートの設定パネルの「計算方法」（自動・データ テーブル以外自動・手動、保存前に再計算、反復計算・最大反復回数・変化の最大値、再計算実行）・F9 | ✓ `calculation`・`calculate` | △ `Application.Calculation`（自動・手動）・`Iteration`・`MaxIterations`・`MaxChange`・`Calculate`（データ テーブル以外自動と保存前に再計算は互換レイヤーからは設定しない） |
| 新しいブック | ✗ | ✓ `ras book new`（CSV・JSON から） | ✓ `Workbooks.add`・`saveAs` |
| 表示の設定（倍率・枠線・見出し・改ページ プレビュー・ページ レイアウト）の保存 | ✓（改ページ プレビューはページの区切りも描く。ページ レイアウトはシートを用紙ごとに表示する） | ✓ `view` | ✓ `Window` |
| 印刷範囲 | ✓ | ✓ `printArea` | ✓ `PageSetup.printArea` |
| ページ設定（用紙・向き・拡大縮小とページ数に合わせる・余白・ページ中央・ヘッダーとフッター・印刷タイトル・枠線と見出しの印刷・ページの方向・白黒・先頭ページ番号） | ✓ ページ レイアウト タブ（余白・印刷の向き・サイズ・印刷タイトル・拡大縮小印刷・シートのオプション）、ページ設定ダイアログ | ✓ `pageSetup` | ✓ `PageSetup`（`orientation`・`paperSize`・`zoom`・`fitToPagesWide` / `fitToPagesTall`・`leftMargin` など・`centerHorizontally` / `centerVertically`・`leftHeader` など・`printTitleRows` / `printTitleColumns`・`printGridlines`・`printHeadings`・`order`・`blackAndWhite`・`firstPageNumber`） |
| 簡易印刷・コメントとメモの印刷・セルのエラーの印刷 | ✓ ページ設定ダイアログのシート（ページ レイアウト表示・印刷プレビューに描く。画面表示イメージのメモは描かない） | ✓ `pageSetup` の `draft`・`printComments`・`printErrors` | ✓ `PageSetup.draft`・`printComments`・`printNotes`・`printErrors` |
| 先頭ページ・奇数/偶数ページで別のヘッダーとフッター | ✓ ページ設定ダイアログのヘッダー/フッター（偶数ページ・先頭ページ） | ✓ `pageSetup` の `differentFirst`・`differentOddEven`・`firstHeader` など・`scaleWithDoc`・`alignWithMargins` | ✓ `PageSetup.differentFirstPageHeaderFooter`・`oddAndEvenPagesHeaderFooter`・`firstPage` / `evenPage` |
| ヘッダー・フッターの画像 | ✓ ページ設定ダイアログのヘッダー/フッターの「図…」 | ✓ `pageSetup` の `pictures` | ✓ `PageSetup.leftHeaderPicture` など・`HeaderFooter.picture`（`Graphic.filename`・`height`・`width`） |
| 印刷プレビュー・印刷 | ✓ ページ レイアウト → 印刷プレビュー（Ctrl+P）。印刷はブラウザーの印刷（VS Code ではブラウザーで開く） | ✗ | ✗ `printOut`・`printPreview` |
| 改ページ（挿入・解除・移動） | ✓（改ページ プレビューで見て、区切りと印刷範囲の端をドラッグする） | ✓ `pageBreak`（`move` で移動） | ✓ `HPageBreaks` / `VPageBreaks`（`add`・`HPageBreak.location` の設定・`dragOff`・`delete`）・`Range.pageBreak`・`resetAllPageBreaks` |
| 外部リンクの更新・変更・解除 | ✓ データ → リンクの編集 | ✓ `externalLink` | ✓ `Workbook.updateLink` / `changeLink` / `breakLink`・`linkSources`・`linkInfo` |

## 読み取り

| 内容 | シートプレビュー・`ras book view` | `ras book dump` / `diff` | Excel 互換レイヤー |
|---|---|---|---|
| セルの値・数式・表示形式 | ✓ | ✓ | ✓ |
| 書式 | ✓ | △ `--styles`（フォント・塗りつぶし・罫線だけ。配置・保護・行と列全体の書式は出さない） | ✓ |
| 結合セル・フィルター・名前 | ✓ | ✓ | ✓ |
| テーブル | ✓ | ✓ | ✓ `listObjects` |
| 入力規則 | ✓ | ✓ | ✓ `Range.validation` |
| 条件付き書式 | ✓（結果を描く） | ✓（ルール） | ✓ `formatConditions`・結果の `displayFormat` |
| メモ | ✓ | ✓ | ✓ |
| スレッド形式のコメント | ✓ | ✓（セル・作成者・日時・本文・返信・解決済み） | ✓ `commentsThreaded` |
| ハイパーリンク | ✓ | ✓ | ✓ |
| 図形・画像・コントロール・グラフ | ✓ | ✓（種類・名前・位置・文字、グラフの種類・系列・タイトル・凡例。図形の書式は ✗） | ✓ `Shapes`・`OLEObjects`・`ChartObjects`（グラフは種類・系列・タイトル・凡例） |
| ウィンドウ枠の固定・分割・表示の設定 | ✓ | ✓ | ✓ `Window` |
| ページ設定 | ✓（ページ レイアウト表示・印刷プレビューに描く） | ✓（既定と違う設定） | ✓ `PageSetup` |
| グループ化・アウトライン | ✓（グループの線とボタンを描く） | ✓（行と列のレベル・詳細を表示していない集計行と集計列・集計の位置） | ✓ `outlineLevel`・`showDetail`・`Worksheet.outline` |
| シートの保護の状態 | ✓ | ✓ | ✓ `protectContents` |
| 外部リンク | ✓ データ → リンクの編集 | ✓ | ✓ `linkSources`・`linkInfo`、数式の `formula` |

## 揃っていないところ

上の表から、揃っていないところを取り出したものです。

1. **互換レイヤーに無い編集（シートプレビューと `ras book edit` にはある）:** テーブルの作成と変更（`ListObjects.add` など。読むのはできる）、カラー スケール・データ バー・アイコン セットの条件付き書式の追加。互換レイヤーで追加・削除・変更した図形・コントロールとグラフは、保存のときに `ras book edit` の同じ編集（`shape`・`picture`・`control`・`activeX`・`object`・`chart`）をファイルに行う（グループの中の図形の変更と、ActiveX コントロールのキャプション・値も）。同じ編集の実装（`crates/ras-workbook` の `book` と `patch`）があるので、互換レイヤーのメンバーから呼ぶ。
2. **CLI に無いもの（シートプレビューにはある）:** 置換。
   **互換レイヤーにだけあるもの:** ふりがなの読みを MS-IME から作る（`setPhonetic`。Excel の「ふりがなの編集」は読みの無いセルでこれを行う）。シートプレビューと `ras book edit` では読みを入力する。
3. **`ras book dump` / `diff` が出さないもの:** 配置などの書式、図形の書式（塗りつぶし・線など）、グラフの書式（色・軸の設定など）。
4. **CLI の入口が分かれているもの:** シートの追加・複製・削除・名前の変更は `ras sheet`（`objects/` のファイルも変える）と `ras book edit --op sheet`（ブックだけ）、セルの編集は `--set` などのフラグと `--op` の 2 通りがある。使い分けは `ras book edit --help`・`ras sheet --help` と [ブックを編集する](site/guide/book-edit.md#どれを使うか) に書き、プロジェクトのブックに `--op sheet` を使うと警告を出す。
5. **どこにも無いもの:** 小計。入れるときは `Op` に足し、3 つの入口に同時に出す。

新しい操作を足すときは、`Op`（`ras book edit`）→ シートプレビューの画面 → 互換レイヤーのメンバーの順に、この表の 3 つの列を埋めます。
