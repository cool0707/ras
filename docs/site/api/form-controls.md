---
title: フォームの部品
description: ユーザーフォームに置くプログレスバー（ProgressBar）とファイル・フォルダーの選択欄（FilePicker）。
api: progressbar, filepicker
---

ユーザーフォームのデザイン（`forms/<名前>.form.json`）に置ける、RAS が用意する部品です。MSForms に無いものを、ラベル・テキスト ボックス・ボタンを組み合わせて作ります。フォームには、このクラスのオブジェクトがコントロールの名前（`this.pbWork`）で置かれ、ほかのコントロールと同じようにプロパティを読み書きして操作します。

## プログレスバー（ProgressBar）

```json
{ "id": "pb", "name": "pbWork", "type": "ProgressBar", "caption": "処理中", "value": 0,
  "left": 12, "top": 12, "width": 240, "height": 24 }
```

書き込み時に 4 つのラベル（`<名前>_Track`・`<名前>_Bar`・`<名前>_Caption`・`<名前>_Value`）になります。バーの色（`barColor`）をデザインで指定しなければ、フォームを読み込んだときに Windows のアクセント カラーにします。

## ファイル・フォルダーの選択欄（FilePicker）

```json
{ "id": "fp", "name": "fpBook", "type": "FilePicker", "left": 12, "top": 12, "width": 240,
  "title": "ブックを選択", "filters": [{ "description": "Excel ブック", "extensions": "*.xlsx; *.xlsm" }] }
```

パスを入れるテキスト ボックス `<名前>_Text` と、その右にくっつけたボタン `<名前>_Button` になります。ボタンを押すと `Application.FileDialog` を表示し、選んだパスを欄に入れます。欄には直接入力・貼り付けもできます。

```typescript
// forms/frmImport.ras
@on("fpBook.Change")                       // 欄のイベント（入力・貼り付け・ボタンで選んだとき）
function changed() {
    this.btnOK.enabled = this.fpBook.path != "";
}

@on("btnOK.Click")
function ok() {
    this.pbWork.caption = "読み込み中";
    this.pbWork.value = 50;
    this.close(this.fpBook.path);           // 欄の（最初の）パス
}
```
