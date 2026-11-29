---
title: VBA
description: RAS に同梱の VBA 標準ライブラリの型定義（msgBox・inputBox・文字列・日付・数値の関数、定数、Err・Debug）。
api: VBA, FileIO, vba.d.ras
---

RAS に同梱している VBA 標準ライブラリの型定義です。関数・定数・`err` / `debug` はトップレベルに、型と列挙型は名前空間 `VBA` にあります。RAS のソースでは camelCase で書きます（`msgBox`、`inputBox`、`uBound`）。生成される VBA には各項目の「VBA:」の綴りが出力されます。

`Open` / `Print #` / `Close` などのファイルの文は、`FileIO` の関数として書きます（[早見表](../guide/cheatsheet.md) の「ファイルの読み書き」）。文字コードを指定した読み書きは [fs](../api/fs.md) を使います。
