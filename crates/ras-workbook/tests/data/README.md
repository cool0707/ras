# Test data

`edit.xlsm` is the workbook the tests of `ras_workbook::patch` (`ras book edit`) edit: cells with
formulas across sheets, a formula the stand-in does not work out (a VBA function), merged cells,
a conditional format, a validation, a filter, a note, a button with a macro, a hyperlink, defined
names, a chart, a table and a VBA project.

It is made by `edit.py` with [XlsxWriter](https://github.com/jmcnamara/XlsxWriter) 3.2.9. Its VBA
project is `xlsxwriter_vbaProject.bin` of `crates/ras-ovba/tests/fixtures` (BSD-2-Clause,
Copyright (c) 2013-2026 John McNamara; the licence text is there, `LICENSE-XlsxWriter.txt`).

`excel-smartart-object.xlsx` was saved by Excel 2021 (Japanese, Windows 11): a SmartArt process
of three steps and a text file embedded as an icon (挿入 → オブジェクト → ファイルから, アイコンで
表示). The author and the paths in the embedded package were replaced (`RAS`, `user0000`).

`links/links.xlsx` was saved by Excel 2021 with formulas that use the workbooks beside it
(`links/src.xlsx`, `links/src2.xlsx`; a name refers to one, an array formula uses one); the
absolute paths Excel writes beside its links (`xxl21:alternateUrls`) were taken out, so that its
links are to the workbooks beside it wherever it is. The tests of the external links
(`book/ext_links.rs`, `ras book edit`'s `links`) read it.
