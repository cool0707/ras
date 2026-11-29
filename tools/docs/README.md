# リファレンスサイト（GitHub Pages）

https://cool0707.github.io/ras/ のリファレンスを作るスクリプトです。原稿は `docs/site/`、プレイグラウンド（`web/`）は `playground/` に入ります。

```sh
cd web && npm ci && npm run wasm && npm run build   # コンパイラーの wasm（コード例の検査に使う）とプレイグラウンド
cd tools/docs && npm ci
node build.mjs --playground web/dist --serve       # _site/ を作って http://localhost:8080/ で表示する
```

- **ページ:** `docs/site/site.json` の `nav` がページの並びです。各ページは Markdown で、フロントマターに `title`・`description`、ほかのファイルを表示するなら `source`（早見表・仕様書）、コード例を検査しないなら `check: false` を書きます。
- **API の項目:** 同梱の型定義とライブラリ（`crates/ras-compiler/stdlib/*.ras`）の宣言とドキュメントコメントから作ります。ページのフロントマターの `api:` に、グループ（ライブラリ `fs`・`ras_range`、名前空間 `Excel`・`RasTest`、ファイルのトップレベル `vba.d.ras`）か項目（`dialog.choose`）を並べます。すべての項目がどこか 1 つのページにないとエラーです（内部のものは `site.json` の `internal`、ファイルごと除くものは `hidden`）。Excel・VBA のメンバーとグローバルは、RAS で書く camelCase の綴りで表示します（`names.rs` の `js_name` と同じ規則）。
- **リンク:** インラインのコード `fs.readText`・`Excel.Range`・`msgBox`・`range.lastRow`（変数名から型へは `site.json` の `aliases`）は、その項目へのリンクになります。リポジトリのファイルへのリンクは GitHub へ、`/playground/` はプレイグラウンドへ。リンク切れ・ページ内の見出しのないアンカーはエラーです。
- **コード例の検査:** 各ページの `typescript` のコードブロックを、ページごとに 1 つのプロジェクトとしてプレイグラウンドのコンパイラー（`web/pkg`）でコンパイルし、エラー・警告があれば失敗します。先頭の行が `// src/<名前>.ras`・`// objects/Sheet1.ras`・`// test/…`・`// forms/<名前>.ras` ならそのファイル、ほかは `src/blockN.ras` です。検査しないブロックは ` ```typescript nocheck ` と書きます。
- **公開:** `.github/workflows/pages.yml` が push と pull request で作って検査し、`main` では公開します。
