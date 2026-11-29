---
title: テストの API
description: test/*.test.ras で使う describe・test・expect・フック・ブックの置き換え・ダイアログの置き換え（mock*）。
api: test.d.ras, RasTest
---

テストファイル（`test/**/*.test.ras`）とテスト用のヘルパーモジュールでだけ、`import` なしで使えます。`ras test` が Excel を起動せずに、Excel 互換レイヤーで実行します（VBA には出力しません）。書き方と `ras test` のオプションは [テスト](../guide/test.md) を参照してください。

```typescript
// test/api.test.ras
describe("Sheet1", () => {
    beforeEach(() => {
        Sheet1.range("A1").value = 3;
    });

    test("値を読める", () => {
        expect(Sheet1.range("A1").value).toBe(3);
        expect([1, 2]).toEqual([1, 2]);
    });

    test("確認で「いいえ」を選ぶ", () => {
        const box = mockMsgBox(() => vbNo);
        expect(msgBox("続けますか？", vbYesNo)).toBe(vbNo);
        expect(box.calls.length).toBe(1);
    });
});
```
