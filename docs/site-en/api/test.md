---
title: Test API
description: describe, test, expect, hooks, workbook replacement and dialog replacement (mock*) for use in test/*.test.ras.
api: test.d.ras, RasTest
---

These can be used without `import`, only in test files (`test/**/*.test.ras`) and helper modules for tests. `ras test` runs them on the Excel stand-in without starting Excel (nothing is emitted to VBA). For how to write tests and the `ras test` options, see [Testing](../guide/test.md).

```typescript
// test/api.test.ras
describe("Sheet1", () => {
    beforeEach(() => {
        Sheet1.range("A1").value = 3;
    });

    test("can read a value", () => {
        expect(Sheet1.range("A1").value).toBe(3);
        expect([1, 2]).toEqual([1, 2]);
    });

    test("choose \"No\" in a confirmation", () => {
        const box = mockMsgBox(() => vbNo);
        expect(msgBox("Continue?", vbYesNo)).toBe(vbNo);
        expect(box.calls.length).toBe(1);
    });
});
```
