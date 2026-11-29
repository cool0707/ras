# リファレンスサイト（GitHub Pages）

https://cool0707.github.io/ras/ のリファレンスを作るスクリプトです。原稿は `docs/site/`（英語のページは `docs/site-en/`、`en/` に入る）、プレイグラウンド（`web/`）は `playground/` に入ります。

```sh
cd web && npm ci && npm run wasm && npm run build   # コンパイラーの wasm（コード例の検査に使う）とプレイグラウンド
cd tools/docs && npm ci
node build.mjs --playground web/dist --serve       # _site/ を作って http://localhost:8080/ で表示する
```

- **ページ:** `docs/site/site.json` の `nav` がページの並びです。各ページは Markdown で、フロントマターに `title`・`description`、ほかのファイルを表示するなら `source`（早見表・仕様書）、コード例を検査しないなら `check: false` を書きます。
- **API の項目:** 同梱の型定義とライブラリ（`crates/ras-compiler/stdlib/*.ras`）の宣言とドキュメントコメントから作ります。ページのフロントマターの `api:` に、グループ（ライブラリ `fs`・`ras_range`、名前空間 `Excel`・`RasTest`、ファイルのトップレベル `vba.d.ras`）か項目（`dialog.choose`）を並べます。すべての項目がどこか 1 つのページにないとエラーです（内部のものは `site.json` の `internal`、ファイルごと除くものは `hidden`）。Excel・VBA のメンバーとグローバルは、RAS で書く camelCase の綴りで表示します（`names.rs` の `js_name` と同じ規則）。
- **リンク:** インラインのコード `fs.readText`・`Excel.Range`・`msgBox`・`range.lastRow`（変数名から型へは `site.json` の `aliases`）は、その項目へのリンクになります。リポジトリのファイルへのリンクは GitHub へ、`/playground/` はプレイグラウンドへ。リンク切れ・ページ内の見出しのないアンカーはエラーです。
- **コード例の検査:** 各ページの `typescript` のコードブロックを、ページごとに 1 つのプロジェクトとしてプレイグラウンドのコンパイラー（`web/pkg`）でコンパイルし、エラー・警告があれば失敗します。先頭の行が `// src/<名前>.ras`・`// objects/Sheet1.ras`・`// test/…`・`// forms/<名前>.ras` ならそのファイル、ほかは `src/blockN.ras` です。検査しないブロックは ` ```typescript nocheck ` と書きます。
- **リポジトリの Markdown のリンク:** `node check-links.mjs`（`build.mjs` の後に）が、README.md・README.en.md・`docs/en/` など `docs/site`・`docs/site-en` の外の Markdown（英語の `*.en.md` も）のリンクを GitHub での表示のとおりに検査します。裸の URL の直後に全角文字や `*` が続くもの（GitHub は次の空白までをリンクにするので、`**https://…/**（原稿は` は `…/**（原稿は` へのリンクになる。`[テキスト](URL)` で書く）、無いファイル・見出しへの相対リンク、サイト（`https://cool0707.github.io/ras/…`、英語のサイトは `https://cool0707.github.io/ras/en/…`）の無いページ・アンカーへのリンクはエラーです。
- **英語のページ:** 英語のサイトは `_site/en/`（https://cool0707.github.io/ras/en/ ）です。原稿は `docs/site-en/<パス>.md` で、`docs/site/<パス>.md` と同じパス・同じファイル名にします（フロントマターの `api:`・`check:` は日本語のページと同じ。`source:` は `docs/en/` の英語の原稿）。ページの並びは `docs/site/site.json` の `nav` のとおりで、`docs/site-en/site.json` には `sections`（`nav` の節の日本語の題 → 英語の題）だけを書きます（`aliases`・`internal`・`hidden` は `docs/site/site.json` だけ）。英語のページがまだないときは、日本語のページの本文を「This page has not been translated yet」の注記つきで表示し、警告を出します（エラーにはしない）。画像は日本語のページと同じ相対パス（`../images/…`）で書けば `docs/site/images` のものを使います（英語用に複製しない）。API の項目は、ドキュメントコメントの `@en` の後の英語（`crates/ras-syntax/src/lower.rs` の `localize_doc` と同じ規則。`@en` がなければ日本語）を表示し、種類・「Reference」などビルドが付ける文言も英語になります。`/playground/` へのリンクは `/playground/?lang=en` になります。コード例の検査・リンクと見出しのアンカーの検査（英語の見出しの id）・検索の索引（`en/search.js`）も英語のページごとに行います。
- **言語の切り替え:** 各ページのヘッダーに、もう一方の言語の同じページへのリンクがあり、`<link rel="alternate" hreflang="ja|en|x-default">` を出します。初めて開いたとき、ブラウザの言語（`navigator.languages` の先頭）が日本語でなければ日本語のページから英語のページへ、日本語なら英語のページから日本語のページへ移ります（ブラウザの JavaScript だけで行い、クローラーは移さない）。切り替えのリンクで選んだ言語は `localStorage`（`ras-lang`）に残り、その後は自動では移りません。
- **公開:** `.github/workflows/pages.yml` が push と pull request で作って検査し（`build.mjs` と `check-links.mjs`）、`main` では公開します。
