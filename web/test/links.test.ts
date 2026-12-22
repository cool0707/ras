import assert from "node:assert/strict";
import { test } from "node:test";
import { isWorkbook, linkedFile } from "../src/app/links";

test("the file and the place of a link", () => {
    const at = (address: string, sub = "") => {
        const l = linkedFile(address, sub);
        return [l.path, l.name, l.place];
    };
    assert.deepEqual(at("C:\\files\\報告書.xlsx", "'[報告書.xlsx]第一面 (2)'!$B$3"), ["/files/報告書.xlsx", "報告書.xlsx", "'第一面 (2)'!$B$3"]);
    assert.deepEqual(at("C:\\files\\f\\sub\\a.xlsx", "[a.xlsx]Sheet1!$A$1"), ["/files/f/sub/a.xlsx", "a.xlsx", "Sheet1!$A$1"]);
    assert.deepEqual(at("C:\\files\\a.xlsx", "'It''s'!A1"), ["/files/a.xlsx", "a.xlsx", "'It''s'!A1"]);
    assert.deepEqual(at("C:\\files\\a.xlsx", "'C:\\files\\[a.xlsx]S'!A1"), ["/files/a.xlsx", "a.xlsx", "'S'!A1"]);
    assert.deepEqual(at("file:///C:\\files\\a%20b.xlsx#Sheet1!A1"), ["/files/a b.xlsx", "a b.xlsx", "Sheet1!A1"]);
    assert.deepEqual(at("file://server/share/a.xlsx"), ["/server/share/a.xlsx", "a.xlsx", ""]);
    assert.deepEqual(at("C:\\files\\no#1.xlsx", "Items"), ["/files/no#1.xlsx", "no#1.xlsx", "Items"]);
    assert.deepEqual(at("sub/a.xlsx"), ["/project/sub/a.xlsx", "a.xlsx", ""]);
    assert.deepEqual(at("C:\\files\\100%25.xlsx"), ["/files/100%25.xlsx", "100%25.xlsx", ""]);
    // (A column of a table is not a workbook.)
    assert.deepEqual(at("C:\\files\\a.xlsx", "Table1[Col]"), ["/files/a.xlsx", "a.xlsx", "Table1[Col]"]);
    assert.ok(isWorkbook("A.XLSM") && !isWorkbook("a.csv"));
});
