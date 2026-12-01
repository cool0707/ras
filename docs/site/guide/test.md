---
title: テスト
description: test/*.test.ras に vitest と同じ形で書くテストと、ras test のオプション。ブックの巻き戻し、ダイアログの置き換え。
---

テストは `test/` の `*.test.ras` に、vitest と同じ形で書きます（仕様 §14.12）。テストのファイルとヘルパー（`test/` の `.ras`）はブックには入りません。`ras test` は Excel を起動せず、[Excel 互換レイヤー](run.md#excel-互換レイヤー) で実行します。使える関数とマッチャは [テストの API](../api/test.md) にあります。

```typescript
// test/report.test.ras
import { rebuildReport } from "src/report";

describe("rebuildReport", () => {
    beforeEach(() => useWorkbook("test/fixtures/sales.xlsx"));

    test("D 列に数量の 2 倍を書く", () => {
        rebuildReport();
        expect(Sheet1.cells(2, 4).value).toBe(6);
        expect(Sheet1.range("D2:D4").value).toEqual([[6], [10], [4]]);
    });

    test("確認で「いいえ」を選ぶと何もしない", () => {
        const box = mockMsgBox(() => vbNo);
        expect(msgBox("続けますか？", vbYesNo)).toBe(vbNo);
        expect(box.calls.length).toBe(1);
    });
});
```

```typescript
// src/report.ras
export function rebuildReport() {
    for (let r = 2; r <= 4; r++) {
        const qty = Sheet1.cells(r, 2).value;
        if (isError(qty)) continue;
        Sheet1.cells(r, 4).value = qty as int * 2;
    }
}
```

## ras test

```sh
ras test                          # すべてのテストを実行
ras test test/report.test.ras     # ファイル（またはフォルダー）を指定
ras test -t "rebuildReport"       # 名前（describe > test）に含まれる文字列で絞る
ras test --list                   # 実行せずに一覧を出す
ras test --reporter json          # 結果を JSON Lines で出力（junit で JUnit XML）
ras test --watch                  # 変更を監視して、影響するテストファイルを実行し直す
ras test --ci                     # test.only と、置き換えていないダイアログをエラーにする
ras test --inspect-brk            # デバッガーが接続するまで各テストファイルを最初の行で止める（タイムアウトなし）
ras test -u                       # スナップショット（toMatchSnapshot）を記録し直す
ras test --excel                  # 実際の Excel で実行する（Windows。遅い）
```

- ブックの状態はテストごとに、そのテストを囲む `beforeAll` を実行し終えた時点に戻ります。失敗したテストのブックは `build/test/workbooks/<テストファイル名>/` に保存し、テストの初めから変わったセル（`ras book diff` と同じ形式）を結果に表示します（テストを始めた時点のブックも `.start/` に保存し、VS Code はこれと比べて変わったセルを示します）。
- `describe` / `test` の名前は文字列リテラルで書きます。
- `expect(value).toMatchSnapshot()` は、値を `__snapshots__/<テストファイル名>.snap` に記録したものと比べます（最初の実行で記録し、`ras test -u` で記録し直します）。記録はリポジトリーにコミットします。
- `--excel` は、ブックのコピーにプロジェクトを書き込み、起動した Excel で実行します。テストで読むファイルの場所は `thisWorkbook.path` ではなく `projectDir()` を基準にします。
- テストの入力にするブックは、レシピから `ras book samples` で作れます（[ブックを見る・比べる](book.md)）。
- 終了コードは、すべて成功なら 0、失敗があれば 1、コンパイル エラーなどで実行できなければ 2 です。`ras check` はテストのファイルも検査します。

## CI で実行する

`ras test` は Excel 互換レイヤーで動くので、Linux の CI でそのまま実行できます（Node.js が必要です）。結果は `--reporter junit` で JUnit XML にもできます。

```yaml
# .github/workflows/ras.yml
name: RAS
on: [push, pull_request]
jobs:
  test:
    runs-on: ubuntu-latest
    steps:
      - uses: actions/checkout@v5
      - uses: actions/setup-node@v4
        with: { node-version: 22 }
      - name: Install ras
        env: { GH_TOKEN: "${{ github.token }}" }
        run: |
          gh release download --repo cool0707/ras --pattern 'ras-*-linux-x64.zip' --dir "$RUNNER_TEMP"
          unzip -q "$RUNNER_TEMP"/ras-*-linux-x64.zip -d "$RUNNER_TEMP/ras"
          echo "$RUNNER_TEMP/ras" >> "$GITHUB_PATH"
      - run: ras check --target stand-in
      - run: ras test --ci --reporter junit > test-results.xml
```

本物の Excel で確かめるには、Excel をインストールした Windows の機械を [セルフホステッド ランナー](https://docs.github.com/actions/hosting-your-own-runners) にします。Excel の COM はサービスとして動くランナーからは使えないため、ランナーはログオンしたユーザーの対話セッションで（`run.cmd` で）動かし、Excel のオプション［トラスト センター］［マクロの設定］で「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にしておきます。

```yaml
  excel:
    runs-on: [self-hosted, windows, excel]
    needs: test
    steps:
      - uses: actions/checkout@v5
      - run: ras excel compile          # 生成した VBA を Excel でコンパイルする（コンパイル エラーの位置を .ras で示す）
      - run: ras test --excel --ci --reporter junit > excel-results.xml
      - uses: actions/upload-artifact@v4
        if: failure()
        with: { name: workbooks, path: build/test/workbooks }
```

## VS Code で実行する

VS Code の拡張機能では、テストが **テスト エクスプローラー** に表示され、すべてのテスト・ファイル・`describe`・1 つのテストを ▷ で実行できます（テストファイルの `describe` / `test` の行の左の余白にも ▷ が表示されます）。中では `ras test --reporter json` を実行し、結果をテストごとに表示します。失敗したテストは `expect` の行にメッセージを表示し、期待値と実際の値の差分を開けます。メッセージの［失敗したテストのブックをシートプレビューで表示］ボタン（テスト エクスプローラーのテストの右クリックにもあります）では、失敗した時点のブックを [シートプレビュー](book.md) で開き、テストを始めた時点（`beforeAll` の後）から変わったセルを強調します。「テストのデバッグ」では、テストファイルや `src/` に置いたブレークポイントで止めて、変数を見たりステップ実行したりできます（`ras test --inspect-brk` に VS Code のデバッガーが接続します）。

## テストの生成

VS Code とプレイグラウンドでは、`src/` の `export` された関数の上の「テストを生成」で、その関数を呼んで戻り値を確かめるテストの雛形を `test/<モジュール>.test.ras` に追加できます。引数と期待値は型に合った仮の値になっているので、確かめたい値に書き換えます。
