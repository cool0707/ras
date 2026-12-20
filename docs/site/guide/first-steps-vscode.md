---
title: はじめての RAS（VS Code）
description: VS Code 拡張を入れて、画面の操作だけでプロジェクトを作り、マクロを書いてデバッグ実行し、ブックに書き込むまで。
---

インストールせずに試すなら、[プレイグラウンド](playground.md) をブラウザで開くのが早道です。ここでは、VS Code の画面の操作だけで RAS のプロジェクトを作り、Excel のブックにマクロを書き込むまでを説明します。同じことをコマンドラインで行う手順は [はじめての RAS（コマンドライン）](first-steps-cli.md) にあります。

## ダウンロード

ビルド済みの `ras` と VS Code 拡張は、[Releases](https://github.com/cool0707/ras/releases/latest) からダウンロードできます。

1. [最新のリリース](https://github.com/cool0707/ras/releases/latest) を開く
2. **Assets** から、お使いの環境の zip と、VS Code 拡張 `ras-vscode-0.4.0.vsix` をダウンロードし、zip を展開する

| ファイル | 内容 |
|---|---|
| `ras-v0.4.0-windows-x64.zip` | `ras.exe`、`ras_com.node`、`ras_book.node`（Windows x64） |
| `ras-v0.4.0-windows-arm64.zip` | `ras.exe`、`ras_com.node`、`ras_book.node`（Windows arm64） |
| `ras-v0.4.0-linux-x64.zip` | `ras` と `ras_book.node`（Linux x64。Excel を使わないデバッグ・オフライン書き込み用） |
| `ras-v0.4.0-macos-arm64.zip` | `ras` と `ras_book.node`（macOS arm64。同上） |
| `ras-vscode-0.4.0.vsix` | VS Code 拡張（`.vsix`） |

## 拡張機能を入れる

「拡張機能」ビュー（Ctrl+Shift+X）の右上の `…` から［VSIX からのインストール…］を選び、ダウンロードした `.vsix` を指定します。

<figure class="shot"><img src="../images/vscode/install-vsix.png" alt="拡張機能ビューの … メニュー。一番下に「VSIX からのインストール…」がある" width="760" height="330" loading="lazy"></figure>

`ras`（Windows では `ras.exe`）は、PATH の通った場所に置くか、設定（Ctrl+,）で `ras.path` を検索して、その場所を指定します。拡張は `ras` を言語サーバーとして起動し、補完・エラーの表示・デバッグ実行・ブックへの書き込みはすべて `ras` が行います。

## プロジェクトを作る

［ファイル］→［フォルダーを開く…］で空のフォルダーを開きます。ステータスバーに［RAS プロジェクトを作成］が表示されるので、クリックします（エクスプローラーのフォルダー名の行にある［RAS プロジェクトを作成］のボタン（RAS のロゴ）、コマンドパレット（Ctrl+Shift+P）の「RAS プロジェクトを作成」でも同じです）。

<figure class="shot"><img src="../images/vscode/empty-folder.png" alt="空のフォルダーを開いた VS Code。左下のステータスバーに「RAS プロジェクトを作成」がある" width="480" height="600" loading="lazy"><figcaption>空のフォルダーを開くと、ステータスバーに［RAS プロジェクトを作成］が出ます。</figcaption></figure>

使うブックを選びます。新しく作るなら［新しい空のブックを作成］、手元のブックを使うなら［ほかの場所のブックを取り込む…］です（フォルダーにブックがあれば、それも一覧に出ます）。

<figure class="shot"><img src="../images/vscode/pick-workbook.png" alt="「新しい RAS プロジェクト: ブック」の選択肢。新しい空のブックを作成、ほかの場所のブックを取り込む" width="960" height="190" loading="lazy"></figure>

新しいブックの名前を入力して Enter を押します（既定はフォルダー名）。

<figure class="shot"><img src="../images/vscode/workbook-name.png" alt="「新しい RAS プロジェクト: ブックの名前」の入力欄。myproject.xlsm" width="960" height="190" loading="lazy"></figure>

プロジェクトができると、サンプルのマクロを書いた `src/main.ras` と、ブックのシートプレビューが開きます。サンプルはもうブックに書き込まれています。

<figure class="shot"><img src="../images/vscode/project-created.png" alt="作成したプロジェクト。左にエクスプローラー、中央に src/main.ras、右にブックのシートプレビュー" width="1440" height="900" loading="lazy"></figure>

| ファイル | 内容 |
|---|---|
| `ras.toml` | プロジェクトの設定（ブックの場所など） |
| `src/main.ras` | 標準モジュール Main |
| `AGENTS.md` | AI エージェント向けの手引き |
| `myproject.xlsm` | マクロを書き込むブック |

構成の全体は [プロジェクトの構成](project.md) を参照してください。新しい空のブックの「標準」のフォントは、この PC の表示言語に合わせて Excel が新しいブックに使うものを選びます（日本語なら 游ゴシック 11）。

## マクロを書く

`src/main.ras` を次のように書き換えます。`export` した引数のない関数が、Excel の「マクロ」ダイアログから実行できるマクロになります。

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

`Sheet1.cells(i, 3).` のように `.` を打つと、Excel のメンバーが候補に出ます。選んでいる候補の右には型が表示されます。

<figure class="shot"><img src="../images/vscode/completion.png" alt="Sheet1.cells(i, 3). と打ったところで、activate・address・autoFill などの候補が出ている" width="1440" height="900" loading="lazy"></figure>

- シートはコード名（`Sheet1`）で参照します。
- Excel のメンバーとグローバルは camelCase（`cells`・`value`・`msgBox`）で書きます。
- 型の書き方、TypeScript と違うところは [早見表](cheatsheet.md) にまとまっています。

## 間違いを見つける

入力するそばから型チェックが動き、誤りに波線が付きます。［問題］パネル（Ctrl+Shift+M）に一覧が出て、クリックするとその場所へ移動します。下の例は、どこにも無い関数 `squre` を呼んでいるところです。

<figure class="shot"><img src="../images/vscode/problems.png" alt="squre に赤い波線。問題パネルに「名前 squre が見つかりません ras(E0201)」" width="1440" height="900" loading="lazy"></figure>

## デバッグ実行する

関数の上に出る［デバッグ実行］をクリックすると、その関数を実行します。止めたい行の左端をクリックするか、その行で F9 を押してブレークポイントを置いておくと、そこで止まります。

<figure class="shot"><img src="../images/vscode/codelens.png" alt="squares の上に「実行（Excel 互換レイヤー） | デバッグ実行 | テストを生成」。5 行目の左に赤い丸のブレークポイント" width="1440" height="900" loading="lazy"></figure>

ブレークポイントで止まると、左の［変数］に `i` などの値が、右のシートプレビューにそのときのシートが表示されます。前回止まったときから変わったセルは枠で強調され、［変更されたセル］に一覧が出ます。F5（続行）で次に止まるまで進み、F10・F11 で 1 行ずつ進めます。

<figure class="shot"><img src="../images/vscode/breakpoint.png" alt="5 行目で停止中。変数 i = 3。シートプレビューに A1〜A3 と B1〜B2 が書き込まれ、変更されたセル B2・A3 が強調されている" width="1440" height="900" loading="lazy"></figure>

最後まで実行すると、［デバッグ コンソール］に `msgBox` のメッセージと、実行結果のブックを保存した場所が表示されます。

<figure class="shot"><img src="../images/vscode/debug-finished.png" alt="実行が終わったところ。シートプレビューの A1:B10 に 1〜10 と 2 乗。デバッグ コンソールに [MsgBox] 書き込みました" width="1440" height="900" loading="lazy"></figure>

デバッグ実行がどこで動くかは環境によって違います（詳しくは [デバッグ](debug.md)）。

- **Windows:** 実際の Excel でブックを開いて動かします（同梱の `ras_com.node` を使います）。
- **Mac・Linux や Excel の無い Windows:** Excel 互換レイヤーでブックを読み込んで動かします。元のブックは書き換えず、変更したブックを `build/debug/workbooks/` に保存します。上の画面はこちらです。

Windows では、関数の上に［Excel で実行］も出ます。ブックへ同期してから、Excel でマクロとして実行します。

## ブックに書き込む

**Windows でブックを Excel で開いているとき**は、`.ras` を保存するたびに、開いているブックへ自動で反映します。ステータスバーの［RAS: ブック名］が同期の状態です。ブックを開いていなければ、ステータスバーの［Excel で開く］（コマンドパレットの「RAS: Excel で開く」）で開いて同期できます。

**ブックを開いていないとき**（Mac・Linux を含む）は、エクスプローラーのフォルダー名の行にある［ブックと同期］のボタン（コマンドパレットの「RAS: ブックと同期」）で、Excel を起動せずにブックのファイルへ直接書き込みます。

<figure class="shot"><img src="../images/vscode/sync-now.png" alt="「RAS: ブックと同期」を実行したところ。右下に「RAS: …/myproject.xlsm に書き込みました」の通知" width="1440" height="900" loading="lazy"></figure>

書き込んだら、ブックを Excel で開いて［開発］→［マクロ］から `squares` を実行します。Windows ではコマンドパレットの「RAS: マクロを実行」で、一覧から選んで Excel 上で実行することもできます。Excel 側の VBE で編集したモジュールがあるときは、上書きするかを確認します（[Excel との同期](sync.md)）。

## 次に読むもの

- [早見表](cheatsheet.md): 構文と Excel の操作
- [VS Code 拡張](vscode.md): コマンド・設定・シートプレビュー・デザイナー
- [デバッグ](debug.md): ブレークポイント、`launch.json`、`debugger` 文
- [ユーザーフォーム](forms.md): フォームのデザイナーとコードビハインド
- [シートとブックのコード](sheets.md): イベント（`Worksheet.Change` など）の受け取り方
- [テスト](test.md): `test/*.test.ras` のテスト
- [RAS標準ライブラリ](../api/range.md): Range の拡張メソッド、ファイル・CSV・JSON
