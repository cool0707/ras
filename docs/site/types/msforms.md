---
title: MSForms
description: RAS に同梱の Microsoft Forms 2.0（ユーザーフォームとコントロール）の型定義。
api: MSForms, msforms.d.ras
---

RAS に同梱している Microsoft Forms 2.0 の型定義（抜粋）です。フォームのコードビハインド（`forms/<名前>.ras`）の `this`（フォーム自身）のメンバーと、`TextBox`・`ComboBox`・`ListBox` などのコントロールのメンバーがあります。メンバーは camelCase で書きます（`this.txtName.text`）。

RAS が用意するプログレスバー・ファイルの選択欄は [フォームの部品](../api/form-controls.md) にあります。フォームの作り方は [ユーザーフォーム](../guide/forms.md) を参照してください。
