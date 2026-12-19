// Builds the playground into web/dist/ (what GitHub Pages serves).
//
//   node scripts/build.mjs            build (web/pkg/ must exist: node scripts/build-wasm.mjs)
//   node scripts/build.mjs --serve    build, then serve web/dist/ on http://localhost:8000
//
// The samples are the projects of web/samples/ and examples/: their files are put in the bundle.
import { build } from "esbuild";
import { copyFileSync, existsSync, mkdirSync, readFileSync, readdirSync, rmSync, statSync, writeFileSync } from "node:fs";
import { createServer } from "node:http";
import { dirname, extname, join, relative } from "node:path";
import { createRequire } from "node:module";
import { fileURLToPath } from "node:url";

const require = createRequire(import.meta.url);

const web = dirname(dirname(fileURLToPath(import.meta.url)));
const root = dirname(web);
const dist = join(web, "dist");
const production = !process.argv.includes("--serve");
// The id of this build: the page loads its files with it (src/versioned.ts), so that a browser
// does not mix files of an earlier build kept in its cache with the new ones.
const buildId = Date.now().toString(36);

if (!existsSync(join(web, "pkg", "ras_wasm_bg.wasm"))) {
    console.error("web/pkg/ がありません。先に node scripts/build-wasm.mjs を実行してください");
    process.exit(1);
}

/** A project's files: ras.toml, the .ras files of src/, types/, objects/, test/ and the forms of forms/. */
function project(dir) {
    const files = [];
    const walk = (d) => {
        for (const n of readdirSync(d).sort()) {
            const p = join(d, n);
            if (statSync(p).isDirectory()) walk(p);
            else if (n.endsWith(".ras") || n.endsWith(".form.json")) files.push({ path: relative(dir, p).split("\\").join("/"), text: readFileSync(p, "utf8") });
        }
    };
    for (const sub of ["src", "types", "objects", "forms", "test"]) if (existsSync(join(dir, sub))) walk(join(dir, sub));
    let toml = readFileSync(join(dir, "ras.toml"), "utf8");
    // The playground's workbook is named after the project (a new one, or the one read into the page).
    const name = /^\s*name\s*=\s*"([^"]+)"/m.exec(toml)?.[1] ?? "Book";
    if (!/^\s*workbook\s*=/m.test(toml)) toml = toml.replace(/^\[project\][^\n]*\n/m, (h) => `${h}workbook = "${name}.xlsx"\n`);
    files.unshift({ path: "ras.toml", text: toml });
    return files;
}

/**
 * The workbook a sample opens with: the edits of its book.json (`ras book edit --ops-file`) made
 * on a new workbook, its sheets and the buttons and controls that run its macros. Null: an empty
 * workbook.
 */
function bookOps(dir) {
    const p = join(dir, "book.json");
    return existsSync(p) ? JSON.parse(readFileSync(p, "utf8")) : null;
}

// Each sample in Japanese (web/samples/<id>) and, for the English page, in English
// (web/samples/en/<id>: the same program with English comments and strings, code page 1252).
// A sample without an English version is the Japanese one on both pages.
const sample = (id, dir, title, titleEn) => {
    const en = join(web, "samples", "en", id);
    const enDir = existsSync(en) ? en : dir;
    return { id, title, files: project(dir), book: bookOps(dir), en: { title: titleEn, files: project(enDir), book: bookOps(enDir) } };
};
const samples = [
    // The title begins with the project's name, which is also the workbook's (Hello.xlsx).
    sample("hello", join(web, "samples", "hello"), "Hello（はじめての RAS：表と数式・シートのボタン・テスト）", "Hello (your first RAS: a table, formulas, buttons on the sheet, tests)"),
    sample("sheet-app", join(web, "samples", "sheet-app"), "OrderSheet（ActiveX コントロールとシートのイベントで作る注文表）", "OrderSheet (an order sheet of ActiveX controls and the sheet's events)"),
    sample("forms", join(web, "samples", "forms"), "Forms（ユーザーフォーム：入力の検証・サイズ変更・戻り値）", "Forms (a user form: validation, resizing, its return value)"),
    sample("dialogs", join(web, "samples", "dialogs"), "Dialogs（msgBox・inputBox とコードで作るダイアログ・実行時エラー）", "Dialogs (msgBox, inputBox, dialogs built from code, run-time errors)"),
    sample("data", join(web, "samples", "data"), "DataTools（CSV・正規表現・表の読み書き・Map・JSON）", "DataTools (CSV, regular expressions, tables, Map, JSON)"),
    sample("sales-report", join(root, "examples", "sales-report"), "SalesReport（examples/sales-report）", "SalesReport (examples/sales-report, in Japanese)"),
];

const samplesPlugin = {
    name: "samples",
    setup(b) {
        b.onResolve({ filter: /^virtual:samples$/ }, () => ({ path: "samples", namespace: "samples" }));
        b.onLoad({ filter: /.*/, namespace: "samples" }, () => ({ contents: `export default ${JSON.stringify(samples)};`, loader: "js" }));
    },
};

rmSync(dist, { recursive: true, force: true });
mkdirSync(dist, { recursive: true });
const common = {
    bundle: true,
    format: "esm",
    target: "es2022",
    minify: production,
    sourcemap: production ? false : "inline",
    logLevel: "warning",
    define: { "process.env.NODE_ENV": JSON.stringify(production ? "production" : "development"), RAS_BUILD: JSON.stringify(buildId) },
};
// The page uses modules of the VS Code extension (the Designer's engine, the sheets' events):
// the few Node modules they import are the browser's.
const browserModules = {
    name: "browser-modules",
    setup(b) {
        b.onResolve({ filter: /^(node:)?crypto$/ }, () => ({ path: "crypto", namespace: "browser-modules" }));
        b.onLoad({ filter: /^crypto$/, namespace: "browser-modules" }, () => ({ contents: "export const randomUUID = () => crypto.randomUUID();", loader: "js" }));
        b.onResolve({ filter: /^(node:)?path$/ }, () => ({ path: require.resolve("path-browserify") }));
    },
};
// The codicons of the explorer and the tabs: app.css (and codicon.ttf) next to app.js.
await build({
    ...common,
    entryPoints: [join(web, "src", "main.ts")],
    outfile: join(dist, "app.js"),
    plugins: [samplesPlugin, browserModules],
    nodePaths: [join(web, "node_modules")],
    loader: { ".ttf": "file" },
    assetNames: "[name]",
});
// The VS Code extension's UserForm Designer and form panel (its webviews), for the frames of
// designer.html and runner.html. Their packages are the playground's (package.json).
const vscode = join(root, "editors", "vscode");
await build({
    ...common,
    format: "iife",
    entryPoints: { userFormDesigner: join(vscode, "webview", "userFormDesigner", "App.tsx"), formRunner: join(vscode, "webview", "formRunner", "main.ts") },
    outdir: join(dist, "designer"),
    jsx: "automatic",
    jsxImportSource: "preact",
    loader: { ".ttf": "file" },
    assetNames: "[name]",
    nodePaths: [join(web, "node_modules")],
    tsconfig: join(vscode, "tsconfig.webview.json"),
});
await build({ ...common, entryPoints: [join(web, "src", "worker.ts")], outfile: join(dist, "worker.js") });
// RAS on web (app/index.html): its script next to the playground's, and the same worker under
// app/, where sw.js gives it the Content-Security-Policy of RAS on web (no network).
await build({ ...common, entryPoints: [join(web, "src", "app", "main.ts")], outfile: join(dist, "webapp.js"), plugins: [browserModules], nodePaths: [join(web, "node_modules")] });
// Its code editor (app/editor.html, as Excel's VBE): the playground's editor, with the codicons
// (vbe.css, codicon.ttf) next to its script.
await build({ ...common, entryPoints: [join(web, "src", "app", "vbe.ts")], outfile: join(dist, "vbe.js"), plugins: [browserModules], nodePaths: [join(web, "node_modules")], loader: { ".ttf": "file" }, assetNames: "[name]" });
mkdirSync(join(dist, "app"), { recursive: true });
copyFileSync(join(dist, "worker.js"), join(dist, "app", "worker.js"));
// Installed as an app (PWA): its manifest (the workbooks of the system opened with it).
copyFileSync(join(web, "static", "app", "manifest.webmanifest"), join(dist, "app", "manifest.webmanifest"));
// The pages of the earlier versions: none here (scripts/versions.mjs adds them where the site is built).
const rasVersion = /^version = "([^"]+)"/m.exec(readFileSync(join(root, "Cargo.toml"), "utf8"))[1];
writeFileSync(join(dist, "app", "versions.json"), `${JSON.stringify({ current: rasVersion.split(".").slice(0, 2).join("."), versions: {} }, null, 2)}\n`);
copyFileSync(join(web, "pkg", "ras_wasm_bg.wasm"), join(dist, "ras_wasm_bg.wasm"));
for (const f of ["style.css", "sw.js", "frame.css", "webapp.css"]) copyFileSync(join(web, "static", f), join(dist, f));
// The pages refer to the scripts and styles with the build's id (`app.js?v=<id>`).
for (const f of ["index.html", "designer.html", "runner.html", "app/index.html", "app/editor.html"]) {
    const text = readFileSync(join(web, "static", f), "utf8").replace(/(\b(?:src|href)=")([^":?#]+\.(?:js|css))"/g, `$1$2?v=${buildId}"`);
    writeFileSync(join(dist, f), text);
}
// The icon is the VS Code extension's (also embedded in ras.exe: crates/ras/assets/ras.ico).
copyFileSync(join(root, "editors", "vscode", "images", "icon.png"), join(dist, "icon.png"));
writeFileSync(join(dist, ".nojekyll"), "");
console.log(`web/dist/ を作成しました（${readdirSync(dist).join(", ")}）`);

if (!production) {
    const types = { ".png": "image/png", ".html": "text/html", ".js": "text/javascript", ".css": "text/css", ".wasm": "application/wasm", ".json": "application/json", ".webmanifest": "application/manifest+json" };
    createServer((req, res) => {
        const url = new URL(req.url, "http://localhost");
        let file = join(dist, decodeURIComponent(url.pathname));
        if (existsSync(file) && statSync(file).isDirectory()) file = join(file, "index.html");
        if (!file.startsWith(dist) || !existsSync(file)) {
            res.writeHead(404).end("not found");
            return;
        }
        res.writeHead(200, { "Content-Type": types[extname(file)] || "application/octet-stream" });
        res.end(readFileSync(file));
    }).listen(8000, () => console.log("http://localhost:8000/"));
}
