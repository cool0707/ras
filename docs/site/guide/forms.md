---
title: ユーザーフォーム
description: forms/<名前>.form.json のデザインと RAS のコードビハインドで作るユーザーフォーム。イベント・new の引数・showModal の戻り値。
---

フォームのデザインは `forms/<名前>.form.json`（FormSpec）、イベント処理などのコードは RAS で `forms/<名前>.ras` に書きます。VS Code 拡張とプレイグラウンドのデザイナーで編集でき、`ras pack` / `ras sync` がブックへ書き込みます。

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
- 同じ処理を多くのコントロールに付けるときは、`Initialize` のハンドラで `this.controls.on("Change", (c) => { … })` / `this.btnOK.addEventListener("Click", ok)` のように実行時に付けます（フォームが閉じると外れます）。
- `export function` はフォームの公開メンバーになり、ほかのモジュールから `frmInput.show()` / `frmInput.enteredName()` のように使えます。

## 引数と戻り値

`function constructor(...)` を書くと、`new frmInput("山田")` のように引数を渡してフォームのインスタンスを作れます。`showModal()` はモーダルで表示し、コードビハインドの `this.close(値)` に渡した値を返します（`×` ボタン・値なしの `close()` では型の既定値）。

```typescript
// src/ask.ras
export function askName(): string {
    return new frmInput().showModal();
}
```

## デザイン

- `Image` の画像は `"picture": { "path": "forms/assets/logo.png" }` のように、プロジェクト内の画像ファイル（BMP / JPEG / PNG / GIF / WebP / TIFF / ICO）を指定します。画像はブックに埋め込まれます。
- `ComboBox` / `ListBox` の項目は `"list": ["A", "B"]`、最初の選択は `"selectedIndex": 0` で指定します。
- プログレスバー（`"type": "ProgressBar"`）とファイル・フォルダーの選択欄（`"type": "FilePicker"`）も置けます（[フォームの部品](../api/form-controls.md)）。
- 入力の検証は [入力のバリデーション](../api/validation.md) で、規則を書くだけでエラーをコントロールの下に表示できます。
- Windows の表示スケール（DPI）が 125%・150% などでも、フォームの内側の大きさはデザインどおりになります。

フォームのデザインを作らずにコードだけで作るダイアログは [ダイアログ](../api/dialog.md) を参照してください。

## 既存のフォームの取り込み

VBE で作った既存のフォームは `ras form pull` で `forms/` に取り出せます（デザイン・コード・画像）。コードは VBA から RAS に変換して `forms/<名前>.ras` に書きます。変換できなかった行（`GoTo`・`ReDim` など）は `// TODO(VBA):` のコメントとして残り、警告として表示されます。取り出した後、`ras pack --overwrite` でブックのフォームを `forms/` の内容に置き換えます。

## 動かす

`forms/<名前>.ras` の先頭の CodeLens「▶ Excelで実行 | デバッグ実行」（デザイナーではタイトルバーのボタン）から、フォームを直接動かせます。「Excelで実行」はブックへ同期してから Excel 本体でフォームを表示し（Windows のみ）、「デバッグ実行」はフォームを VS Code のパネルに表示して、コードビハインドをブレークポイント付きでデバッグします（[デバッグ](debug.md)）。プレイグラウンドでは、実行中に表示したフォームをページの上に表示します。
