import assert from "node:assert/strict";
import { test } from "node:test";
import { failureLines, inScope, LineSplitter, nameFilter, parseEvent, parseList } from "../src/testResults";

test("the list of `ras test --list --reporter json` is read", () => {
	const files = parseList('{"files":[{"file":"test/math.test.ras","tests":[{"type":"describe","name":"math","line":1,"column":1,"children":[{"type":"test","name":"adds","line":2,"column":5}]}]}]}');
	assert.equal(files?.length, 1);
	assert.equal(files?.[0].file, "test/math.test.ras");
	assert.equal(files?.[0].tests[0].children?.[0].name, "adds");
	assert.equal(parseList("error: ras.toml not found"), undefined);
	assert.equal(parseList('{"other":1}'), undefined);
});

test("the lines of `ras test --reporter json` are read, other lines are not", () => {
	const event = parseEvent('{"type":"test","file":"test/a.test.ras","name":["a","b"],"line":3,"status":"passed","durationMs":1}');
	assert.equal(event?.type, "test");
	assert.equal(parseEvent("  ✓ a > b"), undefined);
	assert.equal(parseEvent("{broken"), undefined);
	assert.equal(parseEvent('{"no":"type"}'), undefined);
});

test("a stream is cut into lines, whatever its chunks", () => {
	const lines: string[] = [];
	const splitter = new LineSplitter((line) => lines.push(line));
	splitter.push('{"a":');
	splitter.push('1}\r\n{"b"');
	splitter.push(":2}\n");
	splitter.push("tail");
	splitter.end();
	assert.deepEqual(lines, ['{"a":1}', '{"b":2}', "tail"]);
});

test("failures read as `ras test` prints them", () => {
	assert.deepEqual(failureLines({ kind: "expect", matcher: "toEqual", message: "expected [1, 3], actual [1, 2]\n[1]: expected 3, actual 2" }, false), [
		"toEqual: expected [1, 3], actual [1, 2]",
		"[1]: expected 3, actual 2",
	]);
	assert.deepEqual(failureLines({ kind: "error", code: 9, description: "Subscript out of range" }, false), ["Run-time error 9: Subscript out of range"]);
	assert.deepEqual(failureLines({ kind: "error", code: 9, description: "インデックスが有効範囲にありません。" }, true), ["実行時エラー 9: インデックスが有効範囲にありません。"]);
	assert.deepEqual(failureLines({ kind: "hook", hook: "beforeEach", code: 5, description: "bad" }, false), ["beforeEach failed: run-time error 5: bad"]);
	assert.deepEqual(failureLines({ kind: "timeout", description: "did not finish within 10 ms (timeout)" }, false), ["did not finish within 10 ms (timeout)"]);
});

test("`-t` selects by the full name, and only the results inside what was asked for count", () => {
	assert.equal(nameFilter(["math", "adds"]), "math > adds");
	assert.ok(inScope(["math"], ["math", "adds"]));
	assert.ok(inScope(["math", "adds"], ["math", "adds"]));
	assert.ok(!inScope(["math", "adds"], ["math", "adds twice"]));
	assert.ok(!inScope(["math", "adds"], ["math"]));
	assert.ok(inScope([], ["top"]));
});
