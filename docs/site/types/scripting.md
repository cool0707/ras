---
title: Scripting・VBScript・ADODB
description: RAS に同梱の FileSystemObject・Dictionary・正規表現（VBScript.RegExp）・ADODB.Stream の型定義。
api: Scripting, VBScript, ADODB
---

Microsoft Scripting Runtime（`FileSystemObject`・`Dictionary`）、VBScript の正規表現（`RegExp`）、ADO の `Stream` の型定義です。どれも VBA プロジェクトの参照設定には入っていないので、生成する VBA では遅延バインディングになります（変数は `Object`、作成は `CreateObject(…)`、列挙値は数値）。RAS では `new Scripting.FileSystemObject()` / `new Scripting.Dictionary()` / `new VBScript.RegExp()` で作ります。

- 正規表現はリテラル `/^\d+$/i` でも書けます（`VBScript.RegExp` になります）。
- `Map<K, V>` は `Scripting.Dictionary` 相当です。
- ファイルの読み書きには、RAS標準ライブラリの [fs](../api/fs.md) が使えます（文字コードの指定も）。
- Excel なしの実行でも、`Scripting.FileSystemObject`・`Scripting.Dictionary`・`VBScript.RegExp` は使えます。
