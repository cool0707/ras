// Checks the links of the repository's Markdown (README.md, docs/, editors/vscode/README.md, …)
// as GitHub shows them, after build.mjs has made the site (_site/):
//   - a bare URL must not run into the text after it: GitHub's autolink takes everything up to
//     the next space, so `**https://…/**（原稿は` links to `…/**（原稿は`. Write `[text](url)`.
//   - a relative link must name a file of the repository, and its `#anchor` a heading of the
//     Markdown file (GitHub's heading ids);
//   - a link to the published site (https://cool0707.github.io/ras/…) must name a page of the
//     built site, and its `#anchor` an id of that page; a link to the English site
//     (https://cool0707.github.io/ras/en/…) a page of the English site (_site/en/).
// The English Markdown (README.en.md, docs/en/, any other *.en.md) is checked like the rest.
// (The relative links of docs/site and docs/site-en are checked by build.mjs, as the site shows them.)
//
//   node check-links.mjs [--site dir]

import fs from "node:fs";
import path from "node:path";
import { Marked } from "marked";

const ROOT = path.resolve(import.meta.dirname, "../..");
const SITE_URL = "https://cool0707.github.io/ras/";
const siteArg = process.argv.indexOf("--site");
const SITE_DIR = path.resolve(ROOT, siteArg > 0 ? process.argv[siteArg + 1] : "_site");
const SKIP = new Set(["node_modules", "target", ".git", "_site", "dist", "pkg", ".claude"]);

const rel = (f) => path.relative(ROOT, f).split(path.sep).join("/");
const problems = [];
const problem = (where, msg) => problems.push(`${where}: ${msg}`);

function walk(dir) {
  return fs.readdirSync(dir, { withFileTypes: true }).flatMap((e) => {
    if (SKIP.has(e.name)) return [];
    const p = path.join(dir, e.name);
    return e.isDirectory() ? walk(p) : /\.md$/i.test(e.name) || e.name === "llms.txt" ? [p] : [];
  });
}

/** The text with code (fences and inline) blanked out, keeping the line numbers. */
function withoutCode(text) {
  return text
    .replace(/^( {0,3})(```|~~~)[\s\S]*?^ {0,3}\2[^\n]*$/gm, (m) => m.replace(/[^\n]/g, " "))
    .replace(/(`+)[^`\n][\s\S]*?\1/g, (m) => m.replace(/[^\n]/g, " "));
}

const lineOf = (text, index) => text.slice(0, index).split("\n").length;

// ------------------------------------------------------------------ GitHub's heading ids

const anchorCache = new Map();
const unescape = (s) =>
  s.replace(/&(amp|lt|gt|quot|#39);/g, (m, e) => ({ amp: "&", lt: "<", gt: ">", quot: '"', "#39": "'" })[e]);

/** The ids GitHub gives the headings of a Markdown file (as github-slugger), and explicit ids. */
function anchors(file) {
  if (anchorCache.has(file)) return anchorCache.get(file);
  const text = fs.readFileSync(file, "utf8").replace(/^---\n[\s\S]*?\n---\n/, "");
  const ids = new Set();
  const seen = new Map();
  const marked = new Marked({ gfm: true });
  const visit = (tokens) => {
    for (const t of tokens) {
      if (t.type === "heading") {
        const plain = unescape(marked.parseInline(t.text).replace(/<[^>]+>/g, ""));
        const base = plain
          .toLowerCase()
          .replace(/[^\p{L}\p{M}\p{N}\p{Pc} -]/gu, "")
          .replace(/ /g, "-");
        const n = seen.get(base) ?? 0;
        seen.set(base, n + 1);
        ids.add(n ? `${base}-${n}` : base);
      }
      if (t.tokens && t.type !== "heading") visit(t.tokens);
      if (t.items) visit(t.items);
    }
  };
  visit(marked.lexer(text));
  for (const m of text.matchAll(/\b(?:id|name)="([^"]+)"/g)) ids.add(m[1]);
  anchorCache.set(file, ids);
  return ids;
}

// ------------------------------------------------------------------ the published site

const siteIds = new Map();
function checkSiteUrl(where, url) {
  if (!fs.existsSync(SITE_DIR)) return;
  const [p, hash] = url.slice(SITE_URL.length).split("#");
  if (p.startsWith("playground/")) return;
  let file = path.join(SITE_DIR, decodeURI(p) || "index.html");
  if (p.endsWith("/") || (fs.existsSync(file) && fs.statSync(file).isDirectory())) file = path.join(file, "index.html");
  else if (!path.extname(file)) file += ".html";
  if (!fs.existsSync(file)) return problem(where, `サイトにページがない: ${url}`);
  if (!hash) return;
  if (!siteIds.has(file)) siteIds.set(file, new Set([...fs.readFileSync(file, "utf8").matchAll(/\bid="([^"]+)"/g)].map((m) => unescape(m[1]))));
  if (!siteIds.get(file).has(decodeURIComponent(hash))) problem(where, `サイトのページに #${decodeURIComponent(hash)} がない: ${url}`);
}

// ------------------------------------------------------------------ check

const files = walk(ROOT);
let count = 0;
for (const file of files) {
  const raw = fs.readFileSync(file, "utf8");
  const text = withoutCode(raw);
  const inSite = /^docs\/site(-en)?\//.test(rel(file));

  // Bare URLs (autolinks) that take in the text after them.
  const bare = text.replace(/\]\([^)\s]*\)|<https?:[^>\s]*>|="[^"]*"|='[^']*'/g, (m) => " ".repeat(m.length));
  for (const m of bare.matchAll(/https?:\/\/[^\s<]+/g)) {
    // GitHub drops trailing ASCII punctuation (and an unbalanced `)`) from an autolink.
    const url = m[0].replace(/[?!.,:*_~'")]+$/, "");
    if (/[^\x00-\x7F]|\*/.test(url)) {
      problem(`${rel(file)}:${lineOf(text, m.index)}`, `URL の後ろの文字までリンクになる: ${url}（[テキスト](URL) か <URL> で書く）`);
    }
  }

  // Links: [text](target) and href/src="target".
  const links = [...text.matchAll(/\]\(\s*<?([^)\s>]+)>?(?:\s+"[^"]*")?\s*\)/g), ...text.matchAll(/\b(?:href|src)="([^"]+)"/g)];
  for (const m of links) {
    const target = m[1];
    const where = `${rel(file)}:${lineOf(text, m.index)}`;
    count++;
    if (target.startsWith(SITE_URL)) {
      checkSiteUrl(where, target);
      continue;
    }
    if (/^[a-z][a-z0-9+.-]*:|^\/\//i.test(target)) continue;
    if (inSite) continue; // build.mjs checks these, as the site resolves them
    const [p, hash] = target.split("#");
    const dest = p ? path.resolve(path.dirname(file), decodeURI(p)) : file;
    if (!rel(dest) || rel(dest).startsWith("..") || !fs.existsSync(dest)) {
      problem(where, `リンク先がない: ${target}`);
      continue;
    }
    if (hash && /\.md$/i.test(dest) && !anchors(dest).has(decodeURIComponent(hash))) {
      problem(where, `${rel(dest)} に見出し #${decodeURIComponent(hash)} がない`);
    }
  }
}

if (!fs.existsSync(SITE_DIR)) console.warn(`(${rel(SITE_DIR)} がないので、サイトへのリンクは検査していない。先に build.mjs を実行する)`);
if (problems.length) {
  console.error(problems.map((p) => "error: " + p).join("\n"));
  console.error(`\n${problems.length} 件の問題があります`);
  process.exit(1);
}
console.log(`Markdown ${files.length} ファイル、リンク ${count} 件を検査`);
