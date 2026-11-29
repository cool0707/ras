---
title: RAS
description: TypeScript に似た構文で書き、VBA に変換して Excel で動かす言語 RAS のリファレンス。型チェック・テスト・Excel なしの実行つきで Excel のマクロを開発できます。
---

<div class="hero">
<div class="hero-text">
<div class="badges"><span class="badge strong">TypeScript ライクな構文</span><span class="badge">VBA（.bas / .cls）へ変換</span><span class="badge">Excel なしで実行・テスト</span></div>
<h1 class="hero-title">Excel VBAのための、<br>もうひとつの言語。</h1>
<p class="lead">RASは、TypeScriptライクな構文で開発し、Excel VBAコードにコンパイルするスクリプト言語です。</p>
<div class="cta"><a class="button primary" href="/playground/">ブラウザで試す</a><a class="button" href="guide/first-steps-vscode.md">はじめての RAS</a><a class="button" href="guide/cheatsheet.md">早見表</a></div>
</div>
<img class="hero-logo" src="../../editors/vscode/images/icon.png" alt="">
</div>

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

Excel / VBA のメンバーとグローバルは、JavaScript の命名規則（camelCase）で書きます（`ws.cells(r, 1).value`、`msgBox(...)`）。生成される VBA には本来の綴り（`ws.Cells(r, 1).Value`）が出力されます。

<div class="cards">
<div class="card"><h3><a href="/playground/">プレイグラウンド</a></h3><p>インストールせずに、ブラウザで RAS を書いて VBA に変換し、Excel なしで実行・テストできます。.xlsm でダウンロードも。</p></div>
<div class="card"><h3><a href="guide/first-steps-vscode.md">はじめての RAS（VS Code）</a></h3><p>VS Code 拡張を入れて、画面の操作でプロジェクトを作り、デバッグ実行してブックに書き込むまで。</p></div>
<div class="card"><h3><a href="guide/first-steps-cli.md">はじめての RAS（コマンドライン）</a></h3><p><code>ras init</code>・<code>ras check</code>・<code>ras run</code>・<code>ras pack</code> で、プロジェクトを作ってブックに書き込むまで。</p></div>
<div class="card"><h3><a href="guide/cheatsheet.md">早見表</a></h3><p>TypeScript との違い、型、構文、Excel の操作、テスト、コマンドを 1 ページで。</p></div>
<div class="card"><h3><a href="guide/run.md">Excel なしで動かす</a></h3><p><code>ras run</code>・<code>ras test</code>・<code>ras book</code> で、Mac・Linux・CI でも「書く → 動かす → 確かめる」。</p></div>
<div class="card"><h3><a href="api/range.md">同梱のライブラリ</a></h3><p>Range の拡張メソッド、fs・csv・json・xml、コードで組み立てるダイアログ、入力のバリデーション。</p></div>
<div class="card"><h3><a href="types/excel.md">Excel・VBA の型定義</a></h3><p>補完と型チェックに使う、Excel・VBA・Office・MSForms・Scripting のメンバーの一覧。</p></div>
</div>

## RAS でできること

<section class="feature">

### Excel VBA開発を、まるごと快適に。

<p class="feature-lead">書く、確かめる、ブックに入れる、直す。VBE では手作業だった開発の流れを、VS Code とコマンドラインでひと続きにします。</p>

<div class="points">
<div class="point"><h4>型チェック</h4><p><code>int</code> / <code>string</code> などの型と Excel のオブジェクトの型で、実行する前に誤りが分かります。暗黙の型変換、<code>Set</code> の付け忘れ、選択中のシートへの依存といった VBA の罠も警告します。</p></div>
<div class="point"><h4>補完</h4><p>Excel・VBA のメンバーの補完、ホバーでの型と説明、引数の情報、定義へのジャンプ、名前の変更、未インポートの名前の自動 <code>import</code>。プレイグラウンドでも同じ補完が使えます。</p></div>
<div class="point"><h4>コンパイル</h4><p>読みやすい VBA（.bas / .cls）に変換します。セルを 1 つずつ読み書きするループは Range と配列の一括転送に、<code>map</code> / <code>filter</code> はループになります。<code>ras pack</code> は Excel を起動せずにブックへ書き込み、<code>ras sync</code> は開いているブックに反映します。</p></div>
<div class="point"><h4>テスト</h4><p><code>test/*.test.ras</code> に vitest と同じ形でテストを書き、<code>ras test</code> で実行します。ブックはテストごとに元の状態に戻り、<code>msgBox</code> などのダイアログは置き換えられます。</p></div>
<div class="point"><h4>デバッグ</h4><p>VS Code で <code>.ras</code> にブレークポイントを置き、ステップ実行、変数・ウォッチ式の確認ができます。Windows では実際の Excel に対して、ほかの環境では Excel 互換レイヤーに対して動かします。</p></div>
<div class="point"><h4>既存の VBA から</h4><p>ブックにある手書きの VBA やユーザーフォームは、RAS に変換して取り込めます。変換できなかった行はコメントで残し、警告で知らせます。</p></div>
</div>

<p class="more"><a href="guide/first-steps-vscode.md">はじめての RAS（VS Code）</a> ・ <a href="guide/first-steps-cli.md">はじめての RAS（コマンドライン）</a> ・ <a href="guide/test.md">テスト</a> ・ <a href="guide/debug.md">デバッグ</a> ・ <a href="guide/sync.md">Excel との同期と取り込み</a></p>

</section>

<section class="feature">

### フォームを作るのも、使うのも、もっと簡単に。

<p class="feature-lead">ドラッグ＆ドロップでデザインする。コードだけで組み立てる。RASなら、用途に合わせてフォームを自由に作れます。イベント処理や入力チェックも、使い慣れたコードで記述できます。</p>

<div class="split">
<div class="split-col">
<p class="split-title">デザイナーで作る</p>
<figure class="shot"><img src="images/form-designer.png" alt="ユーザーフォームのデザイナー。左のツールボックスからコントロールを置き、右のパネルでプロパティを編集する" width="887" height="470" loading="lazy"></figure>

```typescript
// forms/frmEntry.ras — フォームのコード
import * as z from "validation";

const form = new z.FormValidator();

function constructor() {
    form.rule(this.txtName,
        z.string().required("名前を入れてください").max(20));
}

@on("btnOK.Click")
function ok() {
    if (!form.validateAll()) return;  // 欄の下にエラーを表示
    this.close(this.txtName.text);
}
```

</div>
<div class="split-col">
<p class="split-title">コードだけで組み立てる</p>

```typescript
// src/settings.ras — デザインなしで作るダイアログ
import { Dialog, choose } from "dialog";
import * as z from "validation";

export function askExport() {
    const d = new Dialog("エクスポート");
    const kind = d.select("形式", ["CSV", "TSV"]);
    const file = d.file("出力先", dialogType: 2)
        .required("出力先を選んでください");
    const memo = d.text("メモ").rule(z.string().max(200));
    if (d.show() != 0) return;        // 0 が OK
    debug.print(kind.text, file.text, memo.text);
}

export function confirmClear(): boolean {
    const buttons = ["クリア", "キャンセル"];
    return choose("入力をクリアしますか？", buttons, cancel: 1) == 0;
}
```

</div>
</div>

<p class="more"><a href="guide/forms.md">ユーザーフォーム</a> ・ <a href="api/dialog.md">ダイアログ</a> ・ <a href="api/validation.md">入力のバリデーション</a> ・ <a href="api/form-controls.md">フォームの部品</a></p>

</section>

<section class="feature">

### Excelがなくても、開発できる。

<p class="feature-lead">ブックを読み込む Excel 互換レイヤーで、Mac・Linux・CI でも「書く → 動かす → 確かめる」を回せます。元のブックは書き換えません。</p>

<div class="points">
<div class="point"><h4>実行</h4><p><code>ras run</code> で関数を実行し、<code>debug.print</code> の出力、実行時エラーの <code>.ras</code> の位置、変更されたセルを表示します。ダイアログの応答も指定できます。</p></div>
<div class="point"><h4>テスト</h4><p><code>ras test</code> は Excel を起動しないので、CI でそのまま動きます。数式はセルを書き換えるたびに再計算します。</p></div>
<div class="point"><h4>ブックの編集</h4><p><code>ras book</code> で、ブックの中身を見る（<code>dump</code> / <code>view</code>）、実行の前後を比べる（<code>diff</code>）、セル・行・書式を編集する（<code>edit</code>）。VS Code のシートプレビューでも編集できます。</p></div>
</div>

```sh
$ ras run Report.rebuildReport
変更されたセル（Book.xlsx → build/debug/workbooks/Book.xlsx）:
Sheet1:
  D2	（空） → 6
  D3	（空） → 10
差分 2 件（構造 0、セル 2、名前 0）
```

<p class="note">互換レイヤーが対応するのは Excel の機能の一部です。手書き VBA の呼び出しや <code>Application.OnTime</code> など、Excel そのものが必要な操作は動きません。使っている API が対応しているかは <code>ras check --target stand-in</code> で実行の前に分かります。</p>

<p class="more"><a href="guide/run.md">Excel なしで動かす</a> ・ <a href="guide/book.md">ブックを見る・比べる</a> ・ <a href="guide/book-edit.md">ブックを編集する</a> ・ <a href="/playground/">プレイグラウンド</a></p>

</section>

<section class="feature">

### AIエージェントと一緒に開発する。

<p class="feature-lead">型のある言語、すべてを書き出した仕様、Excel なしで結果を確かめられる CLI。AI エージェント（Claude Code など）が推測に頼らずに書いて、自分で確かめられます。</p>

<div class="points">
<div class="point"><h4>手引きと仕様</h4><p><code>ras init</code> がエージェント向けの手引き <code>AGENTS.md</code> を置きます。構文は <code>ras cheatsheet</code>、規則のすべては言語仕様と <code>llms.txt</code> で引けます。</p></div>
<div class="point"><h4>型定義</h4><p>Excel・VBA・Office・MSForms のメンバーは型定義になっていて、存在しないメソッドや引数の誤りは <code>ras check</code> がその場で指摘します。もっともらしい誤りがブックまで届きません。</p></div>
<div class="point"><h4>機械が読める CLI</h4><p>診断は <code>--message-format json</code> で 1 行 1 件の JSON に。<code>ras explain</code> がエラーの直し方を説明し、<code>ras check --fix</code> は機械的に直せる警告を直します。</p></div>
</div>

エージェントは、ブックを推測せずに知り、書いたものを検査し、動かした結果のセルまで確かめられます。

```sh
ras book dump --sheet Sheet1 --range A1:F20   # 1. ブックを知る
ras check --message-format json               # 2. 検査する
ras run Report.rebuildReport                  # 3. 動かす
ras test                                      # 4. 確かめる
```

<p class="more"><a href="guide/ai.md">AI エージェントと使う</a> ・ <a href="guide/cheatsheet.md">早見表</a> ・ <a href="guide/spec.md">言語仕様</a></p>

</section>

対象は Windows 版 Excel（Office 2007 以降、32bit / 64bit）です。
