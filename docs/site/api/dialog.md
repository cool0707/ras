---
title: ダイアログ（dialog）
description: フォームのデザインを作らずに、コードだけで組み立てるダイアログ（choose・Dialog・Progress）。
api: dialog
---

ボタンを選ぶだけのダイアログ、入力欄を並べて OK / キャンセルを付けたダイアログ、処理の進み具合を出すモードレスのプログレスバーを、フォームのデザイン（`forms/`）を作らずにコードだけで作ります。同梱の空のフォーム `RAS_Dialog` がブックに書き込まれ、実行時にコントロールを並べます（このモジュールを使ったときだけ）。

```typescript
import { Dialog, choose, Progress } from "dialog";
import * as z from "validation";

// 任意のボタンを並べたダイアログ: 押したボタンの番号（0 から）。× と Esc は -1
export function confirmClear(): boolean {
    return choose("入力をクリアしますか？", ["クリア", "キャンセル"], title: "確認", cancel: 1) == 0;
}

// 入力欄を並べたダイアログ（既定のボタンは OK・キャンセル）
export function askExport() {
    const d = new Dialog("エクスポート", "出力の設定を選んでください");
    const kind = d.select("形式", ["CSV", "TSV"]);
    const file = d.file("出力先", dialogType: 2).required("出力先を選んでください");
    const head = d.checkbox("見出しを出力する", true);
    const memo = d.text("メモ", "", multiline: true).rule(z.string().max(200));
    if (d.show() != 0) return;                               // 0: OK、1: キャンセル、-1: ×
    debug.print(kind.text, file.text, head.checked, memo.text);
}

// モードレスのプログレスバー（作るとすぐ表示する。中止ボタンか × で cancelled）
export function rebuildAll() {
    const last = Sheet1.lastRow();
    const p = new Progress("集計中", max: last);
    for (let r = 1; r <= last; r++) {
        if (p.cancelled) break;
        p.value = r;
        p.message = `${r} / ${last} 行`;
    }
    p.close();
}
```

フォームのデザインを作るユーザーフォームは [ユーザーフォーム](../guide/forms.md) を参照してください。
