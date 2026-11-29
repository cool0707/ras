---
title: ユーザーフォーム
description: forms/<名前>.form.json のデザインと RAS のコードビハインドで作るユーザーフォーム。イベント・new の引数・showModal の戻り値。
---

フォームのデザインは `forms/<名前>.form.json`（FormSpec）、イベント処理などのコードは RAS で `forms/<名前>.ras` に書きます（仕様 §14.11）。VS Code 拡張とプレイグラウンドのデザイナーで編集でき、`ras pack` / `ras sync` がブックへ書き込みます。

```sh
ras form new frmInput          # forms/frmInput.form.json と forms/frmInput.ras を作成
ras form pull                  # ブックにあるユーザーフォームを forms/ に取り出す（コードは RAS に変換）
```

## コードビハインド

```typescript
// forms/frmInput.ras — this がフォーム、コントロールは this.<名前>
@on("btnOK.Click")
function ok() {
    if (this.txtName.text == "") {
        msgBox("名前を入力してください");
        return;
    }
    this.close(this.txtName.text);
}

@on("txtName.Exit")
function leave(cancel: MSForms.ReturnBoolean) {
    cancel.value = this.txtName.text.length > 20;
}
```

- イベントは `@on("<コントロール名>.<イベント>")`（フォーム自身は `UserForm.Initialize` など）を付けた関数で受け取ります。コンパイラが `Private Sub btnOK_Click()` などのイベントプロシージャを生成します。
- 同じ処理を多くのコントロールに付けるときは、`Initialize` のハンドラで `this.controls.on("Change", (c) => { … })` / `this.btnOK.addEventListener("Click", ok)` のように実行時に付けます（`WithEvents` の変数を持つクラスを生成します。フォームが閉じると外れます。仕様 §12.2.3）。
- `export function` はフォームの公開メンバーになり、ほかのモジュールから `frmInput.show()` / `frmInput.enteredName()` のように使えます。

## 引数と戻り値

`function constructor(...)` を書くと、`new frmInput("山田")` のように引数を渡してフォームのインスタンスを作れます。`showModal()` はモーダルで表示し、コードビハインドの `this.close(値)` に渡した値を返します（`×` ボタン・値なしの `close()` では型の既定値。仕様 §14.11.9）。

```typescript
// src/ask.ras
export function askName(): string {
    return new frmInput().showModal();
}
```

## デザイン

- `Image` の画像は `"picture": { "path": "forms/assets/logo.png" }` のように、プロジェクト内の画像ファイル（BMP / JPEG / PNG / GIF / WebP / TIFF / ICO）を指定します。画像はブックに埋め込まれます。MS-Forms がそのまま保存できる BMP（24 / 32 ビット無圧縮）と JPEG は内容のまま、それ以外は書き込み時に 24 ビットの BMP に変換して埋め込みます（透過部分はコントロールの `backColor` で塗りつぶします。元のファイルは変更しません）。画像の設定は VS Code 拡張のデザイナーだけで行えます（プレイグラウンドのデザイナーではできません）。
- `ComboBox` / `ListBox` の項目は `"list": ["A", "B"]`、最初の選択は `"selectedIndex": 0` で指定します。項目はデザイナの情報としては保存されないため、フォームの読み込み時に項目を設定するコード（`RAS_FormInit`）を生成してコードモジュールに加えます。
- プログレスバー（`"type": "ProgressBar"`）とファイル・フォルダーの選択欄（`"type": "FilePicker"`）も置けます（[フォームの部品](../api/form-controls.md)）。
- 入力の検証は [入力のバリデーション](../api/validation.md) で、規則を書くだけでエラーをコントロールの下に表示できます。
- Windows の表示スケール（DPI）が 125%・150% などでも、フォームの内側の大きさはデザインどおりになります（タイトル バーと枠の差でコントロールが欠けたり余白が出たりしないよう、読み込み時に合わせます。仕様 §14.11.10）。

フォームのデザインを作らずにコードだけで作るダイアログは [ダイアログ](../api/dialog.md) を参照してください。

## 既存のフォームの取り込み

VBE で作った既存のフォームは `ras form pull` で `forms/` に取り出せます（デザイン・コード・画像）。コードは VBA から RAS に変換して `forms/<名前>.ras` に書きます。変換できなかった行（`GoTo`・`ReDim` など）は `// TODO(VBA):` のコメントとして残り、警告として表示されます。FormSpec で表せないプロパティも警告として表示され、`forms/` から書き戻すと既定値になります。取り出した後、`ras pack --overwrite` でブックのフォームを `forms/` の内容に置き換えます。

以前の版の VBA のコードビハインド `forms/<名前>.bas` も、`.ras` が無ければそのまま使えます。`ras form pull --force` で取り込み直すと `.ras` に変換されます。

## ブックへの反映

`ras pack` / `ras sync` がフォームをブックへ書き込みます（[Excel との同期と取り込み](sync.md)）。ブックを Excel で開いたままでも、`ras sync`（および `ras watch`、VS Code の保存時の同期）がフォームを反映します。デザインが変わったフォームは取り込み直し、コードだけが変わったフォームはコードだけを書き換えます。

## 動かす

`forms/<名前>.ras` の先頭の CodeLens「▶ Excelで実行 | デバッグ実行」（デザイナーではタイトルバーのボタン）から、フォームを直接動かせます。「Excelで実行」はブックへ同期してから Excel 本体でフォームを表示し（Windows のみ）、「デバッグ実行」はフォームを VS Code のパネルに表示して、コードビハインドをブレークポイント付きでデバッグします（[デバッグ](debug.md)）。プレイグラウンドでは、実行中に表示したフォームをページの上に表示します。デバッグ実行でのフォームの見た目はブラウザーでの近似で、キー入力・マウスのイベントは起きません（対応範囲は仕様 §14.10.7）。

デザイナーの操作（ツールボックス・プロパティ・ショートカット）は [VS Code 拡張](vscode.md#ユーザーフォーム-デザイナー) にあります。
