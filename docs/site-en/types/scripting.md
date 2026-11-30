---
title: Scripting, VBScript and ADODB
description: The bundled type definitions for FileSystemObject, Dictionary, regular expressions (VBScript.RegExp) and ADODB.Stream.
api: Scripting, VBScript, ADODB
---

These are the type definitions for the Microsoft Scripting Runtime (`FileSystemObject`, `Dictionary`), VBScript regular expressions (`RegExp`) and ADO's `Stream`. None of them is in the VBA project's references, so the generated VBA uses late binding (variables are `Object`, they are created with `CreateObject(…)`, and enum values are numbers). In RAS you create them with `new Scripting.FileSystemObject()` / `new Scripting.Dictionary()` / `new VBScript.RegExp()`.

- Regular expressions can also be written as literals such as `/^\d+$/i` (they become `VBScript.RegExp`).
- `Map<K, V>` corresponds to `Scripting.Dictionary`.
- For reading and writing files, [fs](../api/fs.md) of the RAS standard library is available (including specifying the encoding).
- `Scripting.FileSystemObject`, `Scripting.Dictionary` and `VBScript.RegExp` also work when running without Excel.
