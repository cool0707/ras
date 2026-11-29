---
title: 入力のバリデーション（validation）
description: フォームの入力を zod 風の規則で検証し、エラーをコントロールの下に表示します（FormValidator）。
api: validation
---

ユーザーフォームの入力を、zod 風に組み立てた規則で検証し、エラーを各コントロールの下のラベルに表示します。コントロールで入力を確定した（フォーカスが離れた）時点で検証し、一度確定したコントロールはその後の入力のたびに検証し直します（直すとすぐにエラーが消えます）。

フォームのコードビハインドのモジュール変数に `FormValidator` を置くと、コンパイラがフォームの入力コントロールの `Exit`（入力の確定）と `Change` をその `commit` / `edit` につなぎます。

```typescript
// forms/frmOrder.ras
import * as z from "validation";

const form = new z.FormValidator();       // モジュール変数に置くと、コントロールのイベントがつながる

function constructor() {
    form.rule(this.txtName, z.string().required("名前を入力してください").max(20));
}

@on("btnOK.Click")
function ok() {
    if (!form.validateAll()) return;      // すべて検証してエラーを表示し、最初のエラーへフォーカスを移す
    this.close(this.txtName.text);
}
```

スキーマ（`ValidationSchema`）は `z.string()` / `z.int()` / `z.number()` / `z.date()` / `z.boolean()` で作り、規則のメソッドをつなげます（どれも同じスキーマを返します）。`int` / `number` / `date` に渡すメッセージは、型に合わない入力（`"abc"`）のエラーになります。前の入力によって規則を変えるときは、いつでも `form.rule` / `form.remove` を呼び直せます。

同じスキーマは [ダイアログ](dialog.md) の項目の `rule()` にも渡せます。
