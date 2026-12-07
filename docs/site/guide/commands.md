---
title: コマンド
description: ras のコマンドの一覧（init・check・build・pack・sync・run・test・book・sheet・form・explain など）。
---

`ras <コマンド> --help` で、それぞれのオプションを表示します。プロジェクトのフォルダーの外からは `ras --project <フォルダー> <コマンド>` で指定します。

## プロジェクト

| コマンド | 内容 |
|---|---|
| `ras init [<フォルダー>] [--workbook Book.xlsm]` | `ras.toml`・`src/main.ras`・`AGENTS.md` と、空のマクロ有効ブックを作成する |
| `ras check [--fix]` | 型チェックとリント。`--fix` は機械的に直せる警告（VBA の綴りの名前など）をソースに書き戻す。`--target stand-in` で Excel なしの実行で使えない API も警告する |
| `ras project rename <名前>` | プロジェクトの名前を変える（`ras.toml` の `name`、ブックのファイル名と `workbook`、フォルダーの名前。`--keep-folder`・`--keep-workbook`・`--dry-run`） |
| `ras fmt` | 整形する |
| `ras typegen <タイプライブラリ>` | COM のタイプ ライブラリ（`.tlb` / `.dll` / `.olb`）から型定義を `types/<ライブラリ名>.d.ras` に作る（`-o`・`--stdout`。[プロジェクトの構成](project.md)） |
| `ras build [--release]` | `build/` に `.bas` / `.cls` / `.rasmap` を出力する。`--target js` でデバッグ実行用の JavaScript を `build/debug/` に |
| `ras watch` | 変更を監視して再ビルドする（ブックが閉じていれば pack も行う） |

## ブックへの書き込み（[Excel との同期と取り込み](sync.md)）

| コマンド | 内容 |
|---|---|
| `ras pack [<ブック>] [--overwrite]` | Excel を起動せず、ブックの VBA プロジェクトへ直接書き込む |
| `ras pack --web` | VBA と一緒に、テスト以外のソースをブックに埋め込む（[RAS on web](web.md) で動かせるブックにする。`--no-web` で外す） |
| `ras pack --via-excel` | 画面に表示しない Excel を起動し、その Excel から書き込んで保存する（Windows のみ。ブックのマクロは実行しない） |
| `ras setup [--check] [--yes] [--disable]` | Excel の「VBA プロジェクト オブジェクト モデルへのアクセスを信頼する」を有効にする（`ras sync`・`--via-excel` に必要。Windows のみ） |
| `ras unpack [<ブック>]` | ブック内の手書き VBA を `vba/` に取り出す |
| `ras unpack --web [--out <フォルダー>] <ブック>` | `ras pack --web` で埋め込んだソースを、プロジェクトのフォルダーとして取り出す |
| `ras sync --pull` | ブックのファイルの手書き VBA を `vba/` に取り込む（`vba/` 側だけの変更は残す。[同期](sync.md#手書きの-vba-を-vba-のまま管理する)） |
| `ras sync` | Excel で開いているブックへ反映する（Windows のみ） |
| `ras form new <名前>` / `ras form pull` / `ras form check` | ユーザーフォームの雛形の作成・ブックからの取り出し・検査（[ユーザーフォーム](forms.md)） |
| `ras sheet list` / `add` / `copy` / `rename` / `remove` | シートの一覧・追加・複製・名前の変更・削除を、ブックと `objects/` のファイルに一緒に行う（[シートとブックのコード](sheets.md)） |

## Excel なしで動かす・確かめる

| コマンド | 内容 |
|---|---|
| `ras run [<Module.func>]` | 関数を Excel なしで実行し、出力・エラー・変更されたセルを表示する（[Excel なしで動かす](run.md)） |
| `ras test [<ファイル>...]` | `test/**/*.test.ras` のテストを Excel なしで実行する（[テスト](test.md)） |
| `ras book dump` / `diff` / `grep` / `view` / `edit` | ブックの中身をテキストで出力する・2 つのブックを比べる・全シートを検索する・グリッドで表示する・セルを編集する（[ブックを見る・比べる・編集する](book.md)） |

## 調べる

| コマンド | 内容 |
|---|---|
| `ras explain <コード>` | エラー・警告のコード（`E0301` など）の説明、典型的な原因、直し方 |
| `ras doc <名前>` | Excel・VBA・ライブラリの API のシグネチャ・説明・VBA での名前・互換レイヤーで使えるか（`--list` でメンバーの一覧、`--stand-in` で[互換レイヤーの対応状況](standin.md)） |
| `ras cheatsheet` | 構文と Excel の操作の早見表（[早見表](cheatsheet.md)） |
| `ras lsp --stdio` | 言語サーバーとして起動する（VS Code 拡張が使う） |

`check`・`build`・`pack`・`run`・`test` は `--message-format json` で、診断を 1 行 1 件の JSON で出力します。

```sh
ras check --message-format json
ras explain E0320
ras doc Range.find
ras doc --list Excel.Worksheet
```

コマンドごとの実装状況は [実装状況と検証](status.md#コマンド) にあります。
