import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import { describe, it } from "node:test";

// src/userForm/ is shared with the playground (web/): only src/userForm/vscode/ may use VS Code.
describe("src/userForm", () => {
	it("uses VS Code only in src/userForm/vscode", () => {
		const dir = path.join("src", "userForm");
		const using = fs
			.readdirSync(dir)
			.filter((f) => f.endsWith(".ts") && /from\s+"vscode"|require\("vscode"\)/.test(fs.readFileSync(path.join(dir, f), "utf8")));
		assert.deepEqual(using, []);
	});
});
