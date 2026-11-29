---
title: VBA
description: The bundled type definitions for the VBA standard library (msgBox, inputBox, string, date and number functions, constants, Err and Debug).
api: VBA, FileIO, vba.d.ras
---

These are the type definitions of the VBA standard library bundled with RAS. Functions, constants and `err` / `debug` are at the top level, and types and enums are in the namespace `VBA`. In RAS source they are written in camelCase (`msgBox`, `inputBox`, `uBound`). The generated VBA uses the spelling given in the "VBA:" of each entry.

File statements such as `Open` / `Print #` / `Close` are written as `FileIO` functions ("Reading and writing files" in the [cheat sheet](../guide/cheatsheet.md)). For reading and writing with a specified encoding, use [fs](../api/fs.md).
