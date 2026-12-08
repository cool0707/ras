// The pages of RAS on web of the earlier releases, kept as they were (spec §14.10.11): each
// minor version's last release (its ras-web-vX.Y.Z.zip, the web/dist the release built) is put
// in web/dist/app/X.Y/, and web/dist/app/versions.json lists them for the page of this build,
// which hands a workbook packed by one of them (its manifest.json's `ras`) to that page.
// The version of this build has none (its page is app/ itself).
//
//   GH_TOKEN=… node scripts/versions.mjs      (after node scripts/build.mjs; needs gh and unzip)
import { execFileSync } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

const web = dirname(dirname(fileURLToPath(import.meta.url)));
const root = dirname(web);
const app = join(web, "dist", "app");
if (!existsSync(app)) {
    console.error("web/dist/app/ がありません。先に node scripts/build.mjs を実行してください");
    process.exit(1);
}
const minor = (v) => v.split(".").slice(0, 2).join(".");
const current = minor(/^version = "([^"]+)"/m.exec(readFileSync(join(root, "Cargo.toml"), "utf8"))[1]);
const parts = (v) => v.split(".").map(Number);
const newer = (a, b) => {
    const [x, y] = [parts(a), parts(b)];
    for (let i = 0; i < 3; i++) if ((x[i] || 0) !== (y[i] || 0)) return (x[i] || 0) > (y[i] || 0);
    return false;
};

const gh = (...args) => execFileSync("gh", args, { encoding: "utf8" });
const releases = JSON.parse(gh("release", "list", "--limit", "200", "--exclude-drafts", "--exclude-pre-releases", "--json", "tagName"));
// The last release of each minor version but this build's.
const last = new Map();
for (const { tagName } of releases) {
    const m = /^v(\d+\.\d+\.\d+)$/.exec(tagName);
    if (!m || minor(m[1]) === current) continue;
    const was = last.get(minor(m[1]));
    if (!was || newer(m[1], was)) last.set(minor(m[1]), m[1]);
}
const versions = {};
const temp = mkdtempSync(join(tmpdir(), "ras-web-"));
for (const [v, full] of [...last].sort((a, b) => (newer(a[1], b[1]) ? 1 : -1))) {
    const tag = `v${full}`;
    const zip = join(temp, `ras-web-${tag}.zip`);
    try {
        gh("release", "download", tag, "--pattern", `ras-web-${tag}.zip`, "--dir", temp, "--clobber");
    } catch {
        // (A release from before the page was kept with it.)
        console.log(`${tag}: RAS on web のページがありません`);
        continue;
    }
    const dir = join(app, v);
    rmSync(dir, { recursive: true, force: true });
    mkdirSync(dir, { recursive: true });
    execFileSync("unzip", ["-q", zip, "-d", dir]);
    if (!existsSync(join(dir, "app", "index.html"))) {
        rmSync(dir, { recursive: true, force: true });
        console.log(`${tag}: ページの形が違います`);
        continue;
    }
    versions[v] = { version: full, page: `${v}/app/` };
    console.log(`${tag}: app/${v}/app/ (${readdirSync(dir).length} files)`);
}
rmSync(temp, { recursive: true, force: true });
writeFileSync(join(app, "versions.json"), `${JSON.stringify({ current, versions }, null, 2)}\n`);
