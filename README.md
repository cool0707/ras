<img src="editors/vscode/images/icon.png" alt="RAS" width="96" align="right">

# RAS

**日本語** | [English](README.en.md)

TypeScript に似た構文で書き、VBA に変換して Excel で動かす言語です。型チェック・テスト・Excel なしの実行で、Excel マクロの開発を VS Code とコマンドラインで行えます。

**[▶ ブラウザで試す（プレイグラウンド）](https://cool0707.github.io/ras/playground/)** ・ [リファレンス](https://cool0707.github.io/ras/) ・ [はじめての RAS](https://cool0707.github.io/ras/guide/first-steps-vscode.html) ・ [早見表](https://cool0707.github.io/ras/guide/cheatsheet.html)

## RAS とは

VBA のマクロは、VBE の中で書き、型の誤りは実行して初めて分かり、テストは手で Excel を操作して確かめるのが普通です。RAS では、型のある言語で書いたコードを読みやすい VBA（`.bas` / `.cls`）に変換してブックに書き込みます。

- 書く: VS Code で補完・型チェックを使い、TypeScript に近い構文で書く
- 確かめる: Excel を起動せずに実行・テストする（Mac・Linux・CI でも）
- 届ける: 変換した VBA をブックに書き込む。マクロを使う側に RAS は要りません

## コード例

```typescript
// src/report.ras
@fast
export function rebuildReport() {
    const ws = Sheet1;
    const last = ws.lastRow();
    for (let r = 2; r <= last; r++) {
        ws.cells(r, 3).value = r * 2;      // ループごと Range ⇔ 配列の一括転送に変換される
    }
}

// コレクションは配列と同じように扱える（For Each のループに展開される）
export function visibleSheetNames(): string[] {
    return worksheets.filter(ws => ws.visible == xlSheetVisible).map(ws => ws.name);
}
```

`rebuildReport` から生成される VBA（`ras build` の出力）:

```vba
Public Sub rebuildReport()
    Dim ws As Worksheet
    Dim last As Long
    Dim r As Long
    Dim ras_buf1() As Variant

    If Not RAS_Enter("Report.rebuildReport") Then Exit Sub
    On Error GoTo RAS_Handler
    RAS_SuspendAll
4   Set ws = Sheet1
5   last = RAS_Sheet.RAS_LastRow(ws, False)
6   If last >= 2& Then
        ReDim ras_buf1(0 To last - 2&, 0 To 0)
        For r = 2 To last
7           ras_buf1(r - 2&, 0) = r * 2&
        Next r
        ws.Range(ws.Cells(2, 3), ws.Cells(last, 3)).Value = ras_buf1
    End If
RAS_Exit:
    RAS_ResumeAll
    RAS_Leave
    Exit Sub
RAS_Handler:
    RAS_ErrCapture Err.Number, Err.Source, Err.Description, Erl, "src/report.ras"
    If RAS_Fail("Report.rebuildReport") Then Resume RAS_Exit
    RAS_ResumeAll
    RAS_Leave
    RAS_Rethrow
End Sub
```

- セルを 1 つずつ書くループは、配列に書いてから 1 回で範囲に書き込む形になります。
- `@fast` は画面更新・イベント・自動計算などを止め、終了時（エラーのときも）に元に戻します。
- 行番号は `.ras` の行で、実行時エラーは `.ras` の位置とともに報告されます。

Excel / VBA のメンバーは JavaScript の命名規則（camelCase）で書き、VBA には本来の綴り（`ws.Cells(r, 1).Value`）で出力されます。

## 主な特徴

| 特徴 | 内容 |
|---|---|
| **型チェックと補完** | Excel・VBA の型定義を同梱。暗黙の型変換、`Set` の付け忘れ、存在しないメソッドなどを実行前に指摘します（[早見表](https://cool0707.github.io/ras/guide/cheatsheet.html)・[型定義](https://cool0707.github.io/ras/types/excel.html)） |
| **最適化された VBA** | 一括転送、`map` / `filter` のループへの展開、インライン展開、`DoEvents` の自動挿入（[言語仕様](https://cool0707.github.io/ras/guide/spec.html)） |
| **Excel への書き込みと同期** | `ras pack` は Excel を起動せずにブックへ書き込み、`ras sync` は開いているブックに保存のたびに反映（[Excel との同期と取り込み](https://cool0707.github.io/ras/guide/sync.html)） |
| **既存の VBA の取り込み** | ブックにある手書きの VBA・シートのコード・ユーザーフォームを RAS に変換して取り込み（[同上](https://cool0707.github.io/ras/guide/sync.html#既存のブックの取り込み)） |
| **Excel なしの実行とテスト** | ブックを読み込む Excel 互換レイヤーで `ras run`・`ras test`（vitest と同じ形）を実行（[Excel なしで動かす](https://cool0707.github.io/ras/guide/run.html)・[テスト](https://cool0707.github.io/ras/guide/test.html)） |
| **デバッグ** | VS Code でブレークポイント・ステップ実行。実際の Excel か互換レイヤーに対して動かす（[デバッグ](https://cool0707.github.io/ras/guide/debug.html)） |
| **ユーザーフォーム** | デザイナーで作るフォームと RAS のコードビハインド、コードだけで作るダイアログ、入力のバリデーション（[ユーザーフォーム](https://cool0707.github.io/ras/guide/forms.html)・[ダイアログ](https://cool0707.github.io/ras/api/dialog.html)） |
| **ブックのツール** | ブックの中身を見る・比べる・グリッドで表示する・Excel と同じ操作で編集する（[ブックを見る・比べる](https://cool0707.github.io/ras/guide/book.html)・[ブックを編集する](https://cool0707.github.io/ras/guide/book-edit.html)） |
| **RAS標準ライブラリ** | Range の拡張メソッド、ファイル・CSV・JSON・XML、文字列・配列（[ライブラリ](https://cool0707.github.io/ras/api/range.html)） |
| **AI エージェント向け** | 手引き `AGENTS.md`、JSON の診断、`ras explain`（[AI エージェントと使う](https://cool0707.github.io/ras/guide/ai.html)） |

## ブラウザで試す

[プレイグラウンド](https://cool0707.github.io/ras/playground/) では、インストールせずに RAS を書いて VBA への変換を見たり、Excel なしで実行・テストしたりできます。書いたコードを `.xlsm` でダウンロードすることもできます。すべてブラウザの中で動き、ソースもブックも外へ送りません（[できること](https://cool0707.github.io/ras/guide/playground.html)）。`ras pack --web` でソースを埋め込んだブックは、Excel の無い環境でも [RAS on web](https://cool0707.github.io/ras/guide/web.html) で開いてマクロを動かせます。

## インストール

ビルド済みの `ras`（CLI）と VS Code 拡張は、[Releases](https://github.com/cool0707/ras/releases/latest) からダウンロードします。

1. [最新のリリース](https://github.com/cool0707/ras/releases/latest) を開く
2. **Assets** から、`ras-v0.3.0-windows-x64.zip` などの環境に合ったものと、VS Code 拡張の `ras-vscode-0.3.0.vsix` をダウンロードし、zip を展開する
3. `ras` を PATH の通った場所に置き（または VS Code の設定 `ras.path` で指定）、拡張は「拡張機能」ビューの `…` →「VSIX からのインストール」で入れる

ファイルの一覧と、`ras run` / `ras test` に必要なもの（Node.js と `ras_book.node`）は [はじめての RAS（コマンドライン）](https://cool0707.github.io/ras/guide/first-steps-cli.html#ダウンロード) にあります。

## クイックスタート

```sh
ras init myproject --workbook Book.xlsm   # ras.toml・src/main.ras・空のマクロ有効ブックを作成
cd myproject
ras check                                 # 型チェックとリント
ras run Main.hello                        # Excel なしで実行し、出力・ダイアログ・変更されたセルを表示
ras pack                                  # Excel を起動せずに、Book.xlsm へ VBA を書き込む
```

Book.xlsm を Excel で開き、［開発］→［マクロ］から実行します。VS Code では、空のフォルダーを開いてエクスプローラーの［RAS プロジェクトを作成］から同じことができます。続きは [はじめての RAS（コマンドライン）](https://cool0707.github.io/ras/guide/first-steps-cli.html)・[はじめての RAS（VS Code）](https://cool0707.github.io/ras/guide/first-steps-vscode.html) と、サンプルプロジェクト [examples/sales-report](examples/sales-report) を参照してください。

## ドキュメント

| 知りたいこと | ページ |
|---|---|
| 最初の一歩 | [はじめての RAS（VS Code）](https://cool0707.github.io/ras/guide/first-steps-vscode.html)・[はじめての RAS（コマンドライン）](https://cool0707.github.io/ras/guide/first-steps-cli.html)・[プレイグラウンド](https://cool0707.github.io/ras/guide/playground.html)・[早見表](https://cool0707.github.io/ras/guide/cheatsheet.html) |
| 言語 | [プロジェクトの構成](https://cool0707.github.io/ras/guide/project.html)・[言語仕様](https://cool0707.github.io/ras/guide/spec.html)（[Markdown](docs/RAS_Language_Specification.md)） |
| Excel との連携 | [同期と取り込み](https://cool0707.github.io/ras/guide/sync.html)・[シートとブックのコード](https://cool0707.github.io/ras/guide/sheets.html) |
| ユーザーフォーム | [ユーザーフォーム](https://cool0707.github.io/ras/guide/forms.html)・[ダイアログ](https://cool0707.github.io/ras/api/dialog.html)・[入力のバリデーション](https://cool0707.github.io/ras/api/validation.html) |
| 実行・テスト・デバッグ | [Excel なしで動かす](https://cool0707.github.io/ras/guide/run.html)・[テスト](https://cool0707.github.io/ras/guide/test.html)・[デバッグ](https://cool0707.github.io/ras/guide/debug.html) |
| ブックのツール | [見る・比べる](https://cool0707.github.io/ras/guide/book.html)・[編集する](https://cool0707.github.io/ras/guide/book-edit.html) |
| ツール | [VS Code 拡張](https://cool0707.github.io/ras/guide/vscode.html)・[コマンド](https://cool0707.github.io/ras/guide/commands.html)・[AI エージェントと使う](https://cool0707.github.io/ras/guide/ai.html) |
| API | [RAS標準ライブラリ](https://cool0707.github.io/ras/api/range.html)・[Excel・VBA の型定義](https://cool0707.github.io/ras/types/excel.html) |
| 現状と予定 | [実装状況と検証](https://cool0707.github.io/ras/guide/status.html)・[今後実装する機能](docs/ROADMAP.md) |

リファレンスの原稿は [docs/site](docs/site) にあります。RAS 自体の開発については [CONTRIBUTING.md](CONTRIBUTING.md) を参照してください。

## 動作環境

- 生成した VBA の実行: Windows 版 Excel（Office 2007 以降、32bit / 64bit）。動作の確認は Excel 2021（64bit）で行っており、32bit Office では未検証です（[検証状況](https://cool0707.github.io/ras/guide/status.html#検証状況)）
- 開発: Windows・macOS（arm64）・Linux（x64）。開いているブックとの同期と、実際の Excel に対するデバッグ実行は Windows だけです
- VS Code 1.90 以降（拡張を使う場合）

## ライセンス

[MIT](LICENSE)
