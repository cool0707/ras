# RAS の開発

RAS 自体（コンパイラー・CLI・言語サーバー・VS Code 拡張・プレイグラウンド・リファレンスサイト）を開発するための情報です。RAS を使う側の説明は [README](README.md) と [リファレンス](https://cool0707.github.io/ras/) にあります。

## ビルドとテスト

```sh
cargo test --workspace
cargo clippy --workspace --all-targets -- -D warnings
cargo run -p ras -- --project path/to/project build

cd editors/vscode && npm ci && npm test && npm run package

cd web && npm ci && npm run wasm && npm test && npm run serve   # プレイグラウンド（web/README.md）
```

- リファレンスサイト（GitHub Pages）の作り方とページの書き方: [tools/docs/README.md](tools/docs/README.md)
- 英語のドキュメント: サイトのページは `docs/site-en/`（`docs/site/` と同じパス、[英語のサイト](https://cool0707.github.io/ras/en/)）、早見表・言語仕様は `docs/en/`、README は `README.en.md`。日本語のページを変えたら英語のページも合わせて直します（まだ英語のないページは、サイトでは日本語のまま表示され、ビルドは警告を出す）。同梱の定義のドキュメントコメントは、日本語の後に `@en` と英語を書きます
- 言語仕様の変更履歴: リリースするまでは書きません（冒頭の「〜からの変更」や見出しの「（v0.9で追加）」のような印も付けない）。仕様は現在の内容だけを書き、変更履歴はリリースしたときにそのリリースでの変更として記録します
- プレイグラウンドの開発: [web/README.md](web/README.md)
- 実際の Excel と突き合わせるスクリプト（Windows と Excel が必要）: [tools/README.md](tools/README.md)
- 実装状況と検証の状況: [docs/site/guide/status.md](docs/site/guide/status.md)（[サイト](https://cool0707.github.io/ras/guide/status.html)）

## ディレクトリ

| ディレクトリ | 内容 |
|---|---|
| `crates/ras-syntax` | 字句解析（`logos`）、構文解析（手書き再帰下降、`rowan` のロスレス CST）、AST、フォーマッタ |
| `crates/ras-compiler` | 宣言収集、型チェック、VBA への変換、ランタイム、出力 |
| `crates/ras-ovba` | ブックのファイルの VBA プロジェクトの pack / unpack（OPC パッケージの編集、シートの追加・削除、ユーザーフォームの取り出し）。`vbaProject.bin` そのものの読み書き・MS-OVBA 圧縮は umya-spreadsheet のフォークの `vba` モジュール（xljs と共用）で、その型と関数をここから使えるようにしている |
| `crates/ras-lsp` | 言語サーバ |
| `crates/ras-explain` | 診断コードの説明（`ras explain`。CLI とプレイグラウンドが使う） |
| `crates/ras` | CLI |
| `crates/ras-workbook` | Excel 互換レイヤーのブック（umya-spreadsheet と GridCraft の計算エンジン）、`ras book dump` / `diff` / `view`、`ras book edit`（`patch`: 編集をブックのファイルに書き戻す） |
| `crates/ras-book` | Excel 互換レイヤーを Node に渡すアドオン（`ras_book.node`） |
| `crates/ras-wasm` | コンパイラーとExcel 互換レイヤーの WebAssembly 版（プレイグラウンド用） |
| `editors/vscode` | VS Code 拡張 |
| `web` | プレイグラウンド（GitHub Pages） |
| `vendor/gridcraft-core` | wasm でビルドできるようにした xljs の `gridcraft-core`（[README](vendor/gridcraft-core/README.md)） |
| `examples/sales-report` | サンプルプロジェクト |
| `docs` | 言語仕様・早見表・ROADMAP・ブックの操作の対応表（`book-operations.md`）と、リファレンスサイトの原稿（`docs/site`） |
| `tools` | リファレンスサイトのビルド（`tools/docs`）、実際の Excel との突き合わせ |
