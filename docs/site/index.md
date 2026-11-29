---
title: RAS
description: TypeScript に似た構文で書き、VBA に変換して Excel で動かす言語 RAS のリファレンス。型チェック・テスト・Excel なしの実行つきで Excel のマクロを開発できます。
---

<div class="hero">
<div class="hero-text">
<div class="badges"><span class="badge strong">TypeScript ライクな構文</span><span class="badge">VBA（.bas / .cls）へ変換</span><span class="badge">Excel なしで実行・テスト</span></div>
<h1 class="hero-title">Excel のマクロを、<br>TypeScript のように書く。</h1>
<p class="lead">RAS は、TypeScript に似た構文から VBA へ変換する言語です。型チェック・補完・テスト・Excel なしの実行で、壊れにくいマクロを作れます。生成した VBA は速く、読めるコードです。</p>
<div class="cta"><a class="button primary" href="/playground/">ブラウザで試す</a><a class="button" href="guide/first-steps.md">はじめての RAS</a><a class="button" href="guide/cheatsheet.md">早見表</a></div>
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
<div class="card"><h3><a href="guide/first-steps.md">はじめての RAS</a></h3><p>ras と VS Code 拡張を入れて、プロジェクトを作り、ブックにマクロを書き込むまで。</p></div>
<div class="card"><h3><a href="guide/cheatsheet.md">早見表</a></h3><p>TypeScript との違い、型、構文、Excel の操作、テスト、コマンドを 1 ページで。</p></div>
<div class="card"><h3><a href="guide/run.md">Excel なしで動かす</a></h3><p><code>ras run</code>・<code>ras test</code>・<code>ras book</code> で、Mac・Linux・CI でも「書く → 動かす → 確かめる」。</p></div>
<div class="card"><h3><a href="api/range.md">同梱のライブラリ</a></h3><p>Range の拡張メソッド、fs・csv・json・xml、コードで組み立てるダイアログ、入力のバリデーション。</p></div>
<div class="card"><h3><a href="types/excel.md">Excel・VBA の型定義</a></h3><p>補完と型チェックに使う、Excel・VBA・Office・MSForms・Scripting のメンバーの一覧。</p></div>
</div>

## RAS でできること

- **型チェック:** `int` / `double` / `string` などの型と、Excel のオブジェクトの型で、実行する前に誤りが分かります。`ras check` とエディタが、VBA の罠（暗黙の型変換、`Set` の付け忘れ、選択中のシートへの依存など）も警告します。
- **速い VBA:** セルを 1 つずつ読み書きするループは、Range と配列の一括転送に変換されます。`@fast` で画面更新・自動計算を止め、`map` / `filter` はループに展開されます。
- **Excel なしで実行・テスト:** `ras run` と `ras test` は、ブックを読み込んだ Excel 互換レイヤーで動きます。Mac・Linux・CI・AI エージェントの作業でも、セルの変化まで確かめられます。
- **ブックへの書き込み:** `ras pack` は Excel を起動せずに、ブックの VBA プロジェクトへ直接書き込みます。Excel で開いているブックには `ras sync` で反映します（Windows）。手書きの VBA は RAS に変換して取り込めます。
- **ユーザーフォーム:** デザインは JSON（VS Code 拡張のデザイナーで編集）、コードは RAS で書きます。

対象は Windows 版 Excel（Office 2007 以降、32bit / 64bit）です。
