---
title: はじめての RAS
description: ras と VS Code 拡張を入れて、プロジェクトを作り、ブックにマクロを書き込んで動かすまで。
---

インストールせずに試すなら、[プレイグラウンド](playground.md) をブラウザで開くのが早道です。ここでは、手元のパソコンで RAS のプロジェクトを作り、Excel のブックにマクロを書き込むまでを説明します。

## ダウンロード

ビルド済みの `ras` と VS Code 拡張は、GitHub Actions の成果物として取得できます。

1. [リポジトリ](https://github.com/cool0707/ras) の **Actions** タブで、ワークフロー **CI** の成功した実行を開く
2. ページ下部の **Artifacts** からダウンロードする

| 成果物 | 内容 |
|---|---|
| `ras-windows-x64` | `ras.exe`、`ras_com.node`、`ras_book.node`（Windows x64） |
| `ras-windows-arm64` | `ras.exe`、`ras_com.node`、`ras_book.node`（Windows arm64） |
| `ras-linux-x64` | `ras` と `ras_book.node`（Linux x64。ビルド・チェック・オフライン書き込み・Excel を使わないデバッグ用） |
| `ras-macos-arm64` | `ras` と `ras_book.node`（macOS arm64。同上） |
| `ras-vscode` | VS Code 拡張（`.vsix`） |

`ras` は依存ランタイムのない単一バイナリです。PATH の通った場所に置くか、VS Code の設定 `ras.path` で場所を指定します。`ras run` と `ras test` は、プログラムを JavaScript に変換して実行するため、Node.js（PATH の `node`。無ければ VS Code の実行ファイルを使います）と、`ras` と同じフォルダーに置いた `ras_book.node` が必要です。

VS Code 拡張は「拡張機能」ビューの `…` → 「VSIX からのインストール」で入れられます。

## プロジェクトを作る

VS Code では、空のフォルダーを開いてエクスプローラーの［新しい RAS プロジェクトを作成］（コマンドパレットの「RAS: 新しいプロジェクトを作成」）で、プロジェクトとブックを作成して開けます（`ras init` と `ras pack` を行います）。ブックは、新しい空のマクロ有効ブック、フォルダーにあるブック、ほかの場所のブックから選べます。

コマンドラインでは `ras init` です。

```sh
ras init myproject --workbook Book.xlsm   # ras.toml・src/main.ras・空のマクロ有効ブックを作成
cd myproject
```

できあがるのは次のファイルです（構成の全体は [プロジェクトの構成](project.md)）。

```
myproject/
  ras.toml        プロジェクトの設定（ブックの場所など）
  src/main.ras    標準モジュール Main
  AGENTS.md       AI エージェント向けの手引き
  Book.xlsm       マクロを書き込むブック
```

空のブックの「標準」のフォントは、Excel が新しいブックに使うものを、この PC の表示言語に合わせて選びます（日本語なら 游ゴシック 11、韓国語は 맑은 고딕、中国語（簡体字）は 等线、中国語（繁体字）は 新細明體 12、それ以外は Calibri 11）。

## マクロを書く

`src/main.ras` に関数を書きます。`export` した引数のない関数が、Excel の「マクロ」ダイアログから実行できるマクロになります。

```typescript
// src/main.ras
/** シート 1 の A 列に 1〜10 と、その 2 乗を書く。 */
export function squares() {
    for (let i = 1; i <= 10; i++) {
        Sheet1.cells(i, 1).value = i;
        Sheet1.cells(i, 2).value = i * i;
    }
    msgBox("書き込みました");
}
```

- シートはコード名（`Sheet1`）で参照します。
- Excel のメンバーとグローバルは camelCase（`cells`・`value`・`msgBox`）で書きます。VBA には本来の綴り（`Cells`・`Value`・`MsgBox`）で出力されます。VBA の綴りのままでも動きますが警告になり、`ras check --fix` で一括して書き換えられます（仕様 §15.3.1）。
- 型の書き方、TypeScript と違うところは [早見表](cheatsheet.md) にまとまっています。

## 確かめて、動かす

```sh
ras check                      # 型チェックとリント
ras check --fix                # 機械的に直せる警告（VBA の綴りの名前など）をソースに書き戻す
ras run Main.squares           # Excel なしで実行し、変更されたセルを表示する
```

`ras run` は、`ras.toml` の `workbook` を読み込んだ Excel 互換レイヤーで動き、元のブックは書き換えません（[Excel なしで動かす](run.md)）。

## ブックに書き込む

```sh
ras pack                       # Excel を起動せず、Book.xlsm の VBA プロジェクトへ直接書き込む
```

ブックを Excel で開き、［開発］→［マクロ］から `squares` を実行します。`ras pack` はブックが Excel で開かれていると書き込みません（閉じてから実行してください）。Windows では、Excel で開いたままのブックに `ras sync`（VS Code では保存のたびに自動）で反映できます（[Excel との同期](sync.md)）。

## 次に読むもの

- [早見表](cheatsheet.md): 構文と Excel の操作
- [シートとブックのコード](sheets.md): イベント（`Worksheet.Change` など）の受け取り方
- [テスト](test.md): `test/*.test.ras` のテスト
- [同梱のライブラリ](../api/range.md): Range の拡張メソッド、ファイル・CSV・JSON
- [VS Code 拡張](vscode.md): コマンド・設定・シートプレビュー・デザイナー
- [コマンド](commands.md): `ras` のコマンドの一覧
- サンプルプロジェクト: [examples/sales-report](../../../examples/sales-report)（`ras --project examples/sales-report build`）
