# RAS Playground

RAS をブラウザで書いて VBA に変換し、Excel なしで実行・テストするページです。GitHub Pages
（[cool0707.github.io/ras/playground/](https://cool0707.github.io/ras/playground/)）で公開しています。
サイトの最上位（[cool0707.github.io/ras/](https://cool0707.github.io/ras/)）はリファレンス（`docs/site`、[tools/docs](../tools/docs/README.md) が作る）です。

## しくみ

| 部分 | 中身 |
|---|---|
| `crates/ras-wasm` | コンパイラー（`compile`・`format`・`explain`）、エディタの補完・ホバー・パラメーター情報（`Analysis`）、`ras pack`（`packBook`）、Excel 互換レイヤー（`Book`）、`ras book diff` / `view` / `edit`（`editBook`）を WebAssembly にしたもの。ブックタブの画面（`view.js`）は、実行前のブックへの編集を親のページに `postMessage` し、`main.ts` が `editBook` で書き換えて描き直します。セルへの入力・消去（`set`・`values`・`clear`・`validate`。文字の一部の書式（`set` の `runs`）も）、セルの書式（`format`。行全体・列全体・シート全体も。行全体・列全体の `clearFormats` も）、コピーと貼り付け・フィル・オートフィル・書式のクリア・結合（`copy`・`pasteSpecial`・`fill`・`autofill`・`clearFormats`・`merge`・`unmerge`。いずれも行全体・列全体ではない 20,000 セルまでの範囲）、行の高さ・列の幅（`size`・`fit`。非表示を含まない 4,096 行・列まで）は、開いたままのブックに対して行い（`editLive`）、変わったセルだけを画面に渡します（`{ type: "patch" }`。見た目だけが変わる書式では、セルごとに行・列・スタイルの番号・表示形式の番号の 4 つの数だけを `restyled` として渡し、数の多いときは `Uint32Array` を転送します）。それ以外の編集は `editBook` でファイルを書き換えますが、セルの位置が変わらない編集（行・列の非表示、フィルターなど）は、変わったセルと行・列・フィルターの状態だけを画面に渡します（`takeEditPatch`）。ファイルは、保存・マクロの有効化・ほかの種類の編集などで必要になったときに書き出します（`liveBytes`）。元に戻す・やり直しは、そのセルを前の内容と書式に戻します（`undoLive`）。実行モード（仕様 §14.10.10）では、シートでの操作を worker の `ServeSession`（`ras-main.js --serve`）に渡し、プログラムが変えたブックを `viewRunPage` で描きます |
| `src/main.ts` | 画面: エディタ（CodeMirror）、VBA・問題・実行結果・ブックの表示。ブックタブの図形・コントロールのイベント（`objects/<コード名>.ras` のハンドラー、マクロの登録）も扱います |
| `src/complete.ts` | 補完: 言語サーバーと同じ候補（`.` の後のメンバー、スコープ内の名前、未インポートの名前と `import` の自動追加、`(`・`,` の後の名前付き引数の引数名）を、wasm の `Analysis` から CodeMirror に出します。`fx` の数式の中は `src/formula.ts`（Excel の関数） |
| `src/hover.ts` | ホバー（名前にマウスを置くと型・シグネチャ・説明）とパラメーター情報（`(`・`,` を打つと、呼び出しのシグネチャと書いている引数を呼び出しの上に表示。Ctrl+Shift+Space で開き、Esc で閉じる）。どちらも wasm の `Analysis` の答えです |
| `src/explorer.ts` | エクスプローラー: プロジェクトのファイルを VS Code のようなフォルダーのツリーで表示し、開く・追加（標準モジュール・ファイル・フォーム。標準モジュールは VS Code 拡張の［新しい標準モジュール］と同じく `module1` などの名前を示します）・名前の変更・削除をその場で行います（右クリックのメニュー、↑↓←→・Enter・F2・Delete）。エディタのタブ（`main.ts`）は開いているファイルです |
| `src/designer.ts` | ユーザーフォームのデザイナー。VS Code 拡張のデザイナー（`editors/vscode/webview/userFormDesigner`）を `designer.html` のフレームに表示し、拡張のプロバイダー（`src/userForm/vscode/provider.ts`）が VS Code のドキュメントで行うことを、ページのファイルで行います |
| `src/forms.ts` | 実行中のユーザーフォームの表示。VS Code 拡張のフォームのパネル（`webview/formRunner`）を `runner.html` のフレームでページの上に表示し、ユーザーの操作を Worker に返します（Worker は `Atomics.wait` で待ちます） |
| `src/app/main.ts`・`static/app/index.html`・`static/webapp.css` | RAS on web（`app/`。仕様 §14.10.11）: `ras pack --web` で書き込んだブックを開き、埋め込まれたソースをコンパイルして、ブックタブの実行モードと同じ `ServeSession` でマクロを動かします。ここでは worker がブックのファイルではなく表示のデータを返します（`serve` の `view`。`ServeSnapshot.view` が、すべてのシート（`full`）か、変わったセルだけ（`{ type: "patch" }` にそのまま渡すもの）。ランタイムは要求のたびにファイルを書き出さず（`saveSnapshot` の `keep`）、ページは保存・ファイルに対する編集・しばらく操作が無いときにだけ、worker にファイルを求めます（`{ type: "bytes" }`。描き直しは `{ type: "view" }`）。セルへの入力は `enter`、セルの書式は `format` の要求で worker のブックに直接行い、元に戻すときは `restore` の要求でそのセルを戻します（`Book.saveCells`・`formatCells`・`restoreCells`）。`<base href="../">` で、プレイグラウンドの wasm・`runner.html`・`style.css` を使います。Worker は `app/worker.js`（`worker.js` の写し）で、`sw.js` がネットワークの無い Content-Security-Policy を付けます |
| `src/ui.ts` | プレイグラウンドと RAS on web が共有する画面の部品（`msgBox` / `inputBox` のダイアログ、一覧からの選択、ダウンロード） |
| `src/worker.ts` | 実行用の Web Worker。止まらないプログラムでもページは固まらず、「停止」で終了します |
| `src/runtime/` | ブラウザの中の小さな Node.js（`fs` はメモリ上、`require`、`process`）。`ras build --target js` が出力したデバッグ用の JavaScript（`ras-main.js` / `ras-test-main.js` とランタイム）を、CLI と同じものをそのまま動かします。`ras_book` アドオンの代わりは wasm の `Book` です。各モジュールの Source Map は `.ras` の本文を入れた `data:` URL にして付け直し（`inlineSourceMap`）、ブラウザの開発者ツールで `.ras` のままデバッグできるようにします。デバッグ実行（`RunJob.debug`）では、選んだ関数を始める前に `debugger;` で止めます（仕様 §14.10.10） |
| `static/sw.js` | GitHub Pages ではヘッダーを付けられないため、Service Worker で COOP / COEP を付けて `SharedArrayBuffer` を使えるようにします。`app/` のページと Worker には Content-Security-Policy も付けます。実行中の `msgBox` / `inputBox` は、Worker が `Atomics.wait` で待つ間にページがダイアログを表示して答えます（使えないブラウザでは `ras run` と同じ既定の応答） |
| `samples/` | サンプル（`examples/sales-report` も含めます）。`samples/en/<名前>/` は英語版（同じプログラムで、コメント・文字列・キャプションが英語、`ras.toml` の `codepage = 1252`）。`book.json` は、サンプルを開いたときのブックを新しいブックから作る編集（`ras book edit --ops-file` と同じ形。シートと、マクロを登録したボタン・コントロール）で、ブックタブの実行モードでボタンを押してマクロを実行できます。`test/samples.test.ts`（英語版は `english.test.ts`）が、そのボタン・コントロールを実行モードで押す操作を確かめます |
| `src/i18n.ts` | 表示言語（下の「言語」） |
| `static/designer.html`・`runner.html`・`frame.css` | VS Code 拡張の Webview をフレームで動かすページ。`acquireVsCodeApi` を親のページへの `postMessage` にし、VS Code のテーマの色（`--vscode-*`）をプレイグラウンドの色にします |

`ras_book` アドオン（`crates/ras-book`）とブラウザの `Book` は、どちらも `ras_workbook::js` で値を変換します。アドオンにメソッドを足したら、`ras_workbook::js::call` にも足してください（`cargo test -p ras-workbook` が確かめます）。

## 言語

画面の言語は、ブラウザの言語（`navigator.languages[0] ?? navigator.language`）が `ja` で始まれば日本語、それ以外は英語です。
URL に `?lang=ja` / `?lang=en` を付けると、それに従います（英語のリファレンスからは `?lang=en` 付きでリンクします）。

- `src/i18n.ts` の `lang` と `t("日本語", "English")` で文字列を選びます。`static/index.html` の文字列は日本語のまま書き、英語を `data-i18n`（本文）・`data-i18n-title`・`data-i18n-aria-label` などの属性に書きます（起動時に `translatePage()` が置き換えます）。`<html lang>` も設定し、`style.css` / `frame.css` のフォントは `:root:lang(en)` で英語向け（欧文のシステムフォントが先）になります
- wasm を読み込むところ（ページと Worker）では `set_language(lang)` を呼び、コンパイラーの診断・ホバー・説明とブックタブのページを同じ言語にします。Worker ではプログラムを動かす前に `globalThis.RAS_LANG`（と `process.env.RAS_LANG`）を設定し、ランタイムのメッセージも同じ言語にします
- フォーム デザイナーとフォームのフレーム（`designer.html` / `runner.html`）には `?lang=` を付けて開き、`<html lang>` と `window.RAS_LANG` を設定します
- サンプルと「新しいプロジェクト」は、英語のときは英語版（`codepage = 1252`。ブックに入るダイアログなどの文言が英語になります）を開きます。英語版のない `examples/sales-report` は日本語のままです

## 開発

Rust（`rust-toolchain.toml` のもの）に加えて、次が必要です。

```sh
rustup target add wasm32-unknown-unknown
cargo install wasm-bindgen-cli --version 0.2.130 --locked   # Cargo.lock の wasm-bindgen と同じ版
```

```sh
cd web
npm ci
npm run wasm          # crates/ras-wasm をビルドして web/pkg/ に出力（--dev でデバッグビルド）
npm test              # サンプルのコンパイル・実行・テスト・.xlsm への書き込みを Node で確かめる
npm run check-types
npm run serve         # web/dist/ を作って http://localhost:8000/ で表示
npm run build         # web/dist/ を作る（GitHub Pages に置くもの）
```

`.github/workflows/pages.yml` が、すべての push と pull request でビルドとテストを行い、`main` では GitHub Pages に公開します。
`web/dist/` はリファレンスのサイト（`tools/docs`）の `playground/` に入ります（`node tools/docs/build.mjs --playground web/dist`）。ページは相対パスでファイルを読むので、置く場所に依りません。
初めて公開するときは、リポジトリの Settings → Pages の Source を「GitHub Actions」にしてください。
