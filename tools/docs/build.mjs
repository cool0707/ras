// Builds the reference site (GitHub Pages) into _site/:
//   - the pages are the Markdown of docs/site (front matter: title, description,
//     api, source), listed in docs/site/site.json;
//   - the English site (_site/en/) has the same pages from docs/site-en (same paths; the
//     section titles of the nav in docs/site-en/site.json). A page not translated yet shows
//     the Japanese page with a notice (a warning, not an error);
//   - the API entries (signatures and doc comments) come from the bundled type
//     definitions and libraries (crates/ras-compiler/stdlib): a page lists in `api`
//     the groups (a library `fs`, a namespace `Excel`, the globals of a file
//     `vba.d.ras`) or the entries (`dialog.choose`) it documents, and every entry
//     must be on exactly one page;
//   - the `typescript` code blocks of the pages are compiled with the playground's
//     compiler (web/pkg, `npm run wasm` in web/): errors and warnings fail the build;
//   - with --playground <dir>, the built playground (web/dist) is put in playground/.
// Any problem fails the build (exit code 1).
//
//   node build.mjs [--out dir] [--playground dir] [--serve [port]]

import fs from "node:fs";
import path from "node:path";
import http from "node:http";
import crypto from "node:crypto";
import ts from "typescript";
import { Marked } from "marked";
import hljs from "highlight.js";

const ROOT = path.resolve(import.meta.dirname, "../..");
const SITE = path.join(ROOT, "docs/site");
const SITE_EN = path.join(ROOT, "docs/site-en");
const SITE_URL = "https://cool0707.github.io/ras/";
const STDLIB = path.join(ROOT, "crates/ras-compiler/stdlib");
const REPO = "https://github.com/cool0707/ras";
const args = process.argv.slice(2);
const opt = (name) => {
  const i = args.indexOf(name);
  return i < 0 ? undefined : args[i + 1] && !args[i + 1].startsWith("--") ? args[i + 1] : true;
};
const OUT = path.resolve(ROOT, typeof opt("--out") === "string" ? opt("--out") : "_site");

const problems = [];
const problem = (where, msg) => problems.push(`${where}: ${msg}`);
const warnings = [];
const warning = (where, msg) => warnings.push(`${where}: ${msg}`);
const rel = (p) => path.relative(ROOT, p).split(path.sep).join("/");
const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

const { nav, aliases, internal = [], hidden = [] } = JSON.parse(fs.readFileSync(path.join(SITE, "site.json"), "utf8"));
// The English site's own settings: the nav's section titles by their Japanese titles (the order
// of the pages, aliases, internal and hidden are those of docs/site/site.json).
const siteEn = fs.existsSync(path.join(SITE_EN, "site.json")) ? JSON.parse(fs.readFileSync(path.join(SITE_EN, "site.json"), "utf8")) : {};
const sectionsEn = siteEn.sections ?? {};
for (const k of Object.keys(sectionsEn)) {
  if (!nav.some((s) => s.title === k)) problem("docs/site-en/site.json", `sections: 「${k}」は docs/site/site.json の nav にない`);
}

// ------------------------------------------------------------------ the two languages

/** The texts the build puts on the pages, by language. */
const STR = {
  ja: {
    kind: { interface: "インターフェイス", class: "クラス", enum: "列挙型", type: "型", function: "関数", extension: "拡張メソッド", const: "定数", global: "グローバル" },
    extensionOf: (t) => `拡張メソッド（${t}）`,
    reference: "リファレンス",
    returns: "戻り値",
    deprecated: "非推奨",
    example: "例:",
    property: "引数のあるプロパティです（`x(…) = 値` と代入できます）。",
    msRef: "Microsoft のリファレンス",
    see: "参照",
    member: "メンバー",
    constant: "定数",
    page: "ページ",
    menu: "メニュー",
    searchPlaceholder: "API・ページを検索（/）",
    search: "検索",
    playground: "プレイグラウンド",
    navLabel: "目次",
    toc: "このページの内容",
    edit: "このページを編集",
    homeTitle: "RAS リファレンス",
    other: "English",
    otherLabel: "English version",
    untranslated: "",
  },
  en: {
    kind: { interface: "Interface", class: "Class", enum: "Enum", type: "Type", function: "Function", extension: "Extension method", const: "Constant", global: "Global" },
    extensionOf: (t) => `Extension method (${t})`,
    reference: "Reference",
    returns: "Returns",
    deprecated: "Deprecated",
    example: "Example:",
    property: "A property with arguments (it can be assigned to: `x(…) = value`).",
    msRef: "Microsoft reference",
    see: "See",
    member: "Member",
    constant: "Constant",
    page: "Page",
    menu: "Menu",
    searchPlaceholder: "Search the API and pages (/)",
    search: "Search",
    playground: "Playground",
    navLabel: "Contents",
    toc: "On this page",
    edit: "Edit this page",
    homeTitle: "RAS Reference",
    other: "日本語",
    otherLabel: "日本語版",
    untranslated: "This page has not been translated yet. The Japanese text is shown.",
  },
};

/**
 * The language being built: code, the Markdown's directory, the output's prefix ("" or "en/"),
 * its texts and its pages.
 */
const LANGS = {
  ja: { code: "ja", dir: SITE, prefix: "", t: STR.ja, pages: new Map() },
  en: { code: "en", dir: SITE_EN, prefix: "en/", t: STR.en, pages: new Map() },
};
let L = LANGS.ja;

/**
 * A doc comment in one language (crates/ras-syntax/src/lower.rs: localize_doc): the Japanese
 * text, then `@en` and the English text up to the next `@tag` line; the tags are shared. In
 * English, the English text (the Japanese when there is none); in Japanese, the Japanese text.
 */
function localizeDoc(doc, lang) {
  const parts = [];
  let inEn = false;
  for (const line of doc.split(/\r?\n/)) {
    const t = line.replace(/^\s+/, "");
    const en = /^@en(?=\s|$)/.test(t);
    if (en) {
      inEn = true;
      parts.push(["en", t.slice(3).replace(/^\s+/, "")]);
    } else if (t.startsWith("@")) {
      inEn = false;
      parts.push(["tag", line]);
    } else parts.push([inEn ? "en" : "ja", line]);
  }
  const hasEn = parts.some(([p, l]) => p === "en" && l.trim());
  const skip = lang === "en" && hasEn ? "ja" : "en";
  const out = parts.filter(([p]) => p !== skip).map(([, l]) => l);
  while (out.length && !out[0].trim()) out.shift();
  while (out.length && !out[out.length - 1].trim()) out.pop();
  // A blank line left between the text and the tags is kept; runs of them are not.
  const joined = [];
  for (const l of out) {
    if (!l.trim() && joined.length && !joined[joined.length - 1].trim()) continue;
    joined.push(l);
  }
  return joined.join("\n");
}

// ------------------------------------------------------------------ the bundled definitions

/**
 * The camelCase spelling of a host member or global (crates/ras-compiler/src/names.rs: js_name):
 * `ScreenUpdating` → `screenUpdating`, `VBProject` → `vbProject`, `RGB` → `rgb`.
 */
function jsName(host) {
  const run = /^[A-Z]*/.exec(host)[0].length;
  if (!run) return host;
  const lower = run > 1 && /[a-z]/.test(host[run] ?? "") ? run - 1 : run;
  return host.slice(0, lower).toLowerCase() + host.slice(lower);
}

/** The doc comment just before node, as text (the tags are kept as lines). */
function docOf(node, sf) {
  const ranges = ts.getLeadingCommentRanges(sf.text, node.pos) ?? [];
  const r = ranges.filter((r) => sf.text.startsWith("/**", r.pos)).pop();
  if (!r) return "";
  return sf.text
    .slice(r.pos + 3, r.end - 2)
    .split("\n")
    .map((l) => l.replace(/^\s*\* ?/, ""))
    .join("\n")
    .trim();
}

/** Source text of node (up to its body) without comments and `export` / `declare`, on one line. */
function sig(node, sf, rename) {
  const end = node.body ? node.body.getStart(sf) : node.end;
  let text = sf.text.slice(node.getStart(sf), end);
  if (rename && node.name) {
    // The member's name as RAS code spells it.
    const n = node.name.getStart(sf) - node.getStart(sf);
    text = text.slice(0, n) + rename + text.slice(n + node.name.getText(sf).length);
  }
  return text
    .replace(/\/\*[\s\S]*?\*\//g, "")
    .replace(/\/\/[^\n]*/g, "")
    .replace(/\s+/g, " ")
    .replace(/^(export\s+)?(declare\s+)?/, "")
    .replace(/\s*[;{]\s*$/, "")
    .replace(/\(\s+/g, "(")
    .replace(/,\s*\)/g, ")")
    .trim();
}

const isPrivate = (m) => (ts.getCombinedModifierFlags(m) & (ts.ModifierFlags.Private | ts.ModifierFlags.Protected)) !== 0;
const isExported = (s) => (ts.getCombinedModifierFlags(s) & ts.ModifierFlags.Export) !== 0;

/** The short name of the type an extension method extends (`this: Excel.Range` → `Range`). */
function extendsName(t) {
  if (/\[\]$/.test(t)) return "Array";
  return t.replace(/^\w+\./, "");
}

const units = new Map(); // id -> unit
const groups = new Map(); // group -> [unit]

function addUnit(u) {
  if (units.has(u.id)) {
    // An interface declared twice (merged): one entry.
    const o = units.get(u.id);
    o.heads.push(...u.heads);
    o.docs.push(...u.docs);
    for (const [k, v] of u.members) if (!o.members.has(k)) o.members.set(k, v);
    return;
  }
  units.set(u.id, u);
  if (!groups.has(u.group)) groups.set(u.group, []);
  groups.get(u.group).push(u);
}

/** The members of an interface / class / enum / type literal. */
function membersOf(node, sf, { host, cls }) {
  const out = new Map();
  for (const m of node.members ?? []) {
    if (isPrivate(m)) continue;
    let name;
    if (ts.isConstructorDeclaration(m)) name = "constructor";
    else if (ts.isCallSignatureDeclaration(m)) name = "()";
    else if (ts.isConstructSignatureDeclaration(m)) name = "new";
    else if (ts.isIndexSignatureDeclaration(m)) name = "[]";
    else if (m.name) name = m.name.getText(sf).replace(/^["']|["']$/g, "");
    else continue;
    if (name.startsWith("RAS_") || (cls && name.startsWith("_"))) continue;
    const enumMember = ts.isEnumMember(m);
    const shown = host && !enumMember && !["constructor", "()", "new", "[]"].includes(name) ? jsName(name) : name;
    let s = enumMember ? sig(m, sf) : sig(m, sf, shown !== name ? shown : null);
    if (ts.isConstructorDeclaration(m)) s = s.replace(/^constructor/, `new ${node.name.text}`);
    if (!out.has(shown)) out.set(shown, { name: shown, vba: shown !== name ? name : null, sigs: [], docs: [] });
    const e = out.get(shown);
    e.sigs.push(s);
    const d = docOf(m, sf);
    if (d && !e.docs.includes(d)) e.docs.push(d);
    // `@emitAs CountLarge`: the name written in the VBA.
    const as = /@emitAs\s+(\S+)/.exec(d)?.[1];
    if (as) e.vba = as;
  }
  return out;
}

/** A declaration as a unit: an entry of a page. */
function unitOf(st, sf, { id, group, host, file }) {
  const line = sf.getLineAndCharacterOfPosition(st.getStart(sf)).line + 1;
  const u = { id, group, file, line, heads: [], docs: [], members: new Map(), title: id };
  const doc = docOf(st, sf);
  if (doc) u.docs.push(doc);
  if (ts.isInterfaceDeclaration(st) || ts.isClassDeclaration(st)) {
    u.kind = ts.isClassDeclaration(st) ? "class" : "interface";
    const head = sf.text
      .slice(st.getStart(sf), st.members.pos)
      .replace(/\{\s*$/, "")
      .replace(/\s+/g, " ")
      .replace(/^(export\s+)?(declare\s+)?/, "")
      .replace(/\s+implements\s+RAS_\w+/, "")
      .trim();
    if (head !== `${u.kind} ${st.name.text}`) u.heads.push(head);
    u.members = membersOf(st, sf, { host, cls: u.kind === "class" });
  } else if (ts.isEnumDeclaration(st)) {
    u.kind = "enum";
    u.members = membersOf(st, sf, { host });
  } else if (ts.isTypeAliasDeclaration(st)) {
    u.kind = "type";
    u.heads.push(sig(st, sf));
  } else if (ts.isFunctionDeclaration(st)) {
    const self = st.parameters[0];
    if (self && self.name.getText(sf) === "this" && self.type) {
      u.kind = "extension";
      u.extends = self.type.getText(sf);
    } else u.kind = "function";
    const name = st.name.text;
    const shown = host ? jsName(name) : name;
    if (shown !== name) u.vba = name;
    u.heads.push(sig(st, sf, shown !== name ? shown : null));
  } else if (ts.isVariableStatement(st)) {
    const d = st.declarationList.declarations[0];
    u.kind = host || file.endsWith(".d.ras") ? "global" : "const";
    const name = d.name.getText(sf);
    const shown = host ? jsName(name) : name;
    if (shown !== name) u.vba = name;
    u.heads.push(sig(st, sf).replace(new RegExp(`\\b${name}\\b`), shown));
    if (d.type && ts.isTypeReferenceNode(d.type)) u.typeName = d.type.typeName.getText(sf);
  } else return null;
  const as = /@emitAs\s+(\S+)/.exec(doc)?.[1];
  if (as) u.vba = as;
  return u;
}

function parseStdlib() {
  for (const f of fs.readdirSync(STDLIB).sort()) {
    if (!f.endsWith(".ras")) continue;
    const file = path.join(STDLIB, f);
    const sf = ts.createSourceFile(f, fs.readFileSync(file, "utf8"), ts.ScriptTarget.Latest, true, ts.ScriptKind.TS);
    const dts = f.endsWith(".d.ras");
    const module = f.replace(/(\.d)?\.ras$/, "");
    if (hidden.includes(f)) continue;
    // The host's type libraries (Excel, VBA...): members and globals in camelCase.
    const host = dts && !["core.d.ras", "test.d.ras"].includes(f);
    for (const st of sf.statements) {
      if (ts.isModuleDeclaration(st)) {
        // `declare namespace Excel { … }`, `declare module "kernel32" { … }`.
        const ns = st.name.getText(sf).replace(/^["']|["']$/g, "");
        const dll = ts.isStringLiteral(st.name);
        for (const inner of st.body?.statements ?? []) {
          const name = inner.name?.getText(sf) ?? inner.declarationList?.declarations[0].name.getText(sf);
          if (!name) continue;
          const u = unitOf(inner, sf, { id: `${ns}.${name}`, group: ns, host: host && !dll, file: f });
          if (u) {
            if (dll) u.title = name;
            addUnit(u);
          }
        }
        continue;
      }
      if (!dts && !isExported(st)) continue;
      const decl = st.name?.getText(sf) ?? st.declarationList?.declarations[0].name.getText(sf);
      if (!decl || decl.startsWith("RAS_") && !dts) continue;
      const shown = host ? jsName(decl) : decl;
      const id = dts ? shown : `${module}.${decl}`;
      const u = unitOf(st, sf, { id, group: dts ? f : module, host, file: f });
      if (!u) continue;
      if (u.kind === "extension") {
        // `range.lastRow()`: the entry is named after the type it extends.
        u.id = `${extendsName(u.extends)}.${decl}`;
        u.title = u.id;
      } else if (!dts) u.title = module.startsWith("ras_") ? decl : `${module}.${decl}`;
      if (internal.includes(`${module}.${decl}`)) continue;
      addUnit(u);
    }
  }
}

parseStdlib();

/** The unit of a type name as code writes it (`Excel.Range`, `Range`, `Dialog`). */
const byShortName = new Map();
for (const u of units.values()) {
  if (!["interface", "class", "enum", "type"].includes(u.kind)) continue;
  const short = u.id.replace(/^.*\./, "");
  byShortName.set(short, byShortName.has(short) ? null : u);
}
const typeUnit = (name) => units.get(name) ?? byShortName.get(name.replace(/<.*$/, "")) ?? null;

/** Extension methods by the type they extend (`Excel.Range` → [Range.lastRow, …]). */
const extensions = new Map();
for (const u of units.values()) {
  if (u.kind !== "extension") continue;
  const t = u.extends.replace(/<.*$/, "");
  const key = /\[\]$/.test(t) ? "Array" : t;
  if (!extensions.has(key)) extensions.set(key, new Map());
  extensions.get(key).set(u.id.replace(/^.*\./, ""), u);
}

// ------------------------------------------------------------------ pages

function frontMatter(text) {
  const m = /^---\n([\s\S]*?)\n---\n?/.exec(text.replace(/\r\n/g, "\n"));
  if (!m) return [{}, text];
  const meta = {};
  for (const l of m[1].split("\n")) {
    const kv = /^(\w+):\s*(.*)$/.exec(l);
    if (kv) meta[kv[1]] = kv[2].trim();
  }
  return [meta, text.replace(/\r\n/g, "\n").slice(m[0].length)];
}

function walk(dir) {
  return fs.readdirSync(dir, { withFileTypes: true }).flatMap((e) => (e.isDirectory() ? walk(path.join(dir, e.name)) : [path.join(dir, e.name)]));
}

/** A page's Markdown: [meta, body, srcFile], or null when the file (or its `source:`) is missing. */
function readPage(file) {
  if (!fs.existsSync(file)) return null;
  let [meta, body] = frontMatter(fs.readFileSync(file, "utf8"));
  let srcFile = file;
  if (meta.source) {
    // The body is another Markdown file of the repository (docs/cheatsheet.md).
    srcFile = path.resolve(path.dirname(file), meta.source);
    if (!fs.existsSync(srcFile)) return null;
    body = frontMatter(fs.readFileSync(srcFile, "utf8"))[1].replace(/^# .*\n+/, "");
  }
  return [meta, body, srcFile];
}
const apiOf = (meta) => (meta.api ? meta.api.split(",").map((s) => s.trim()).filter(Boolean) : []);

const pages = LANGS.ja.pages; // "api/fs" -> page (the Japanese site)
for (const sec of nav) {
  for (const p of sec.pages) {
    const file = path.join(SITE, p + ".md");
    const r = readPage(file);
    if (!r) {
      problem("docs/site/site.json", `${p}.md（か、その source:）がない`);
      continue;
    }
    const [meta, body, srcFile] = r;
    pages.set(p, { path: p, out: p, file, srcFile, title: meta.title ?? p, description: meta.description ?? "", api: apiOf(meta), body, section: sec.title, check: meta.check !== "false" });
  }
}
for (const f of walk(SITE)) {
  if (!f.endsWith(".md")) continue;
  const p = rel(f).replace(/^docs\/site\//, "").replace(/\.md$/, "");
  if (!pages.has(p)) problem(rel(f), "site.json の nav にない");
}

// The English pages: docs/site-en/<path>.md, or the Japanese page with a notice.
for (const sec of nav) {
  if (!(sec.title in sectionsEn)) warning("docs/site-en/site.json", `sections に「${sec.title}」の英語の題がない（日本語のまま）`);
  for (const p of sec.pages) {
    const ja = pages.get(p);
    if (!ja) continue;
    const file = path.join(SITE_EN, p + ".md");
    const r = readPage(file);
    const page = { path: p, out: "en/" + p, file, jaFile: ja.file, jaSrcFile: ja.srcFile, section: sectionsEn[sec.title] ?? sec.title };
    if (!r) {
      warning(rel(file), fs.existsSync(file) ? "source: のファイルがない。日本語のページを表示する" : "まだ翻訳されていない。日本語のページを表示する");
      Object.assign(page, { srcFile: ja.srcFile, title: ja.title, description: ja.description, api: ja.api, body: ja.body, check: ja.check, fallback: true });
    } else {
      const [meta, body, srcFile] = r;
      Object.assign(page, { srcFile, title: meta.title ?? p, description: meta.description ?? "", api: apiOf(meta), body, check: meta.check !== "false" });
      if (page.api.join(",") !== ja.api.join(",")) problem(rel(file), `api: が日本語のページ（${ja.api.join(", ")}）と違う`);
    }
    LANGS.en.pages.set(p, page);
  }
}
if (fs.existsSync(SITE_EN)) {
  for (const f of walk(SITE_EN)) {
    if (!f.endsWith(".md")) continue;
    const p = rel(f).replace(/^docs\/site-en\//, "").replace(/\.md$/, "");
    if (!pages.has(p)) problem(rel(f), "日本語のページ（docs/site）がない。docs/site/site.json の nav にない");
  }
}

/** Where each unit is documented: id -> page path ("api/fs"). */
const unitPage = new Map();
for (const pg of pages.values()) {
  pg.units = [];
  for (const name of pg.api) {
    const list = groups.get(name) ?? (units.has(name) ? [units.get(name)] : null);
    if (!list) {
      problem(rel(pg.file), `api: ${name} は同梱の定義（crates/ras-compiler/stdlib）にない`);
      continue;
    }
    for (const u of list) {
      if (unitPage.has(u.id)) {
        // A whole group leaves the entries another page lists by name to that page.
        if (groups.has(name)) continue;
        problem(rel(pg.file), `api: ${u.id} は ${unitPage.get(u.id)}.md にもある`);
        continue;
      }
      unitPage.set(u.id, pg.path);
      pg.units.push(u);
    }
  }
}
// Entries listed by name on another page than their group's: off the group's page.
for (const pg of pages.values()) pg.units = pg.units.filter((u) => unitPage.get(u.id) === pg.path);
for (const u of units.values()) {
  if (!unitPage.has(u.id)) problem(`${rel(path.join(STDLIB, u.file))}:${u.line}`, `${u.id} がどのページの api にもない（docs/site/api/*.md の api: に足すか、site.json の internal に入れる）`);
}

function pageHref(from, to) {
  return path.posix.relative(path.posix.dirname(from), to) + ".html";
}

function unitHref(u, from, member) {
  const p = unitPage.get(u.id);
  if (!p) return null;
  return `${pageHref(from, L.prefix + p)}#${encodeURIComponent(member ? `${u.id}.${member}` : u.id).replace(/%2E/g, ".")}`;
}

/** The unit of a variable's type (`range` → Excel.Range by the aliases of site.json, or a global). */
function typeOfName(a) {
  if (aliases[a]) return aliases[a];
  const g = units.get(a);
  if (g?.typeName) return g.typeName;
  return null;
}

/** A member of a type: its own (camelCase) or an extension method. */
function memberOf(typeName, b) {
  const t = typeUnit(typeName);
  if (t?.members.has(b)) return [t, b];
  const ext = extensions.get(typeName)?.get(b) ?? (t && extensions.get(t.id)?.get(b));
  if (ext) return [ext, null];
  return null;
}

/**
 * Resolves `fs.readText`, `Excel.Range`, `Excel.Range.cells`, `msgBox(...)`, `range.lastRow`
 * (through the aliases of site.json), `application.screenUpdating` (through the global's type)
 * and `Dialog.show` to an entry: [unit, member] or null.
 */
function resolveRef(ref) {
  const t = ref.replace(/^new /, "").replace(/\(.*\)$/, "").replace(/<.*>$/, "");
  if (!/^[A-Za-z_$][\w$]*(\.[A-Za-z_$][\w$]*)*$/.test(t)) return null;
  if (units.has(t)) return [units.get(t), null];
  const parts = t.split(".");
  if (parts.length === 1) {
    // A bare name: a type (`Dialog`, `XmlNode`) or a global (`msgBox`) only.
    const u = byShortName.get(t);
    return u ? [u, null] : null;
  }
  const last = parts.pop();
  const head = parts.join(".");
  if (aliases[head]?.startsWith("module:")) {
    const u = units.get(`${aliases[head].slice(7)}.${last}`);
    return u ? [u, null] : null;
  }
  const owner = units.get(head) ?? byShortName.get(head);
  if (owner?.members.has(last)) return [owner, last];
  if (owner?.typeName) return memberOf(owner.typeName, last);
  const type = typeOfName(head);
  if (type) return memberOf(type, last);
  return null;
}

/** Signature HTML with the type names linked (string literals left alone). */
function linkTypes(code, from, self) {
  return code.replace(/("(?:[^"\\]|\\.)*"|'(?:[^'\\]|\\.)*'|`[^`]*`)|([A-Za-z_$][\w$]*(?:\.[A-Za-z_$][\w$]*)*)|([^"'`A-Za-z_$]+)/g, (all, str, id) => {
    if (str) return `<span class="str">${esc(str)}</span>`;
    if (id) {
      const u = units.get(id) ?? (id.includes(".") ? null : byShortName.get(id));
      if (u && u.id !== self && ["interface", "class", "enum", "type"].includes(u.kind)) {
        const h = unitHref(u, from);
        if (h) return `<a href="${h}">${esc(id)}</a>`;
      }
      return esc(id);
    }
    return esc(all);
  });
}

function renderDoc(doc, from) {
  doc = localizeDoc(doc, L.code);
  if (!doc) return "";
  const body = [];
  const params = [];
  const sees = [];
  let inFence = false;
  for (const l of doc.split("\n")) {
    if (/^```/.test(l)) inFence = !inFence;
    const t = !inFence && /^@(\w+)\s*(.*)$/.exec(l);
    if (t && t[1] === "param") {
      const m = /^(\w+)\s*(?:-\s*)?(.*)$/.exec(t[2]);
      params.push(m ? `- \`${m[1]}\`: ${m[2]}` : `- ${t[2]}`);
    } else if (t && t[1] === "see") sees.push(t[2]);
    else if (t && ["returns", "return"].includes(t[1])) body.push(`\n${L.t.returns}: ${t[2]}`);
    else if (t && t[1] === "deprecated") body.push(`\n**${L.t.deprecated}**: ${t[2]}`);
    else if (t && t[1] === "example") body.push("\n" + L.t.example);
    // An argument-taking property: a call can be assigned to (`ws.cells(1, 2) = v`, spec §3.6.3).
    else if (t && t[1] === "property") body.push("\n" + L.t.property);
    else if (t && t[1] === "emitAs") continue;
    else body.push(l);
  }
  // The lines of a Japanese sentence join without a space.
  let text = body.join("\n").replace(/([^\x00-\x7F])\n(?=[^\x00-\x7F])/g, "$1");
  if (params.length) text += "\n\n" + params.join("\n");
  let html = md(text, { from, check: false });
  for (const s of sees) {
    const url = /^(https?:\/\/\S+)/.exec(s)?.[1];
    html += url ? `<p class="vba"><a href="${esc(url)}">${L.t.msRef}</a></p>` : `<p class="vba">${L.t.see}: ${esc(s)}</p>`;
  }
  return html;
}

/** One declaration as an entry of its page. */
function renderUnit(u, from) {
  const out = [];
  const label = u.kind === "extension" ? L.t.extensionOf(u.extends) : L.t.kind[u.kind];
  out.push(`<section class="api" id="${esc(u.id)}">`);
  out.push(`<h3 class="api-name"><span class="kind">${esc(label)}</span> <a class="self" href="#${esc(u.id)}">${esc(u.title)}</a></h3>`);
  if (u.heads.length) out.push(`<pre class="sig">${u.heads.map((h) => linkTypes(h, from, u.id)).join("\n")}</pre>`);
  if (u.vba) out.push(`<p class="vba">VBA: <code>${esc(u.vba)}</code></p>`);
  for (const d of u.docs) out.push(`<div class="doc">${renderDoc(d, from)}</div>`);
  if (u.members.size) {
    out.push(`<dl class="members">`);
    for (const m of u.members.values()) {
      const id = `${u.id}.${m.name}`;
      out.push(`<dt id="${esc(id)}"><a class="self" href="#${esc(id)}">#</a><pre class="sig">${m.sigs.map((s) => linkTypes(s, from, null)).join("\n")}</pre></dt>`);
      out.push(`<dd>${m.docs.map((d) => renderDoc(d, from)).join("")}${m.vba ? `<p class="vba">VBA: <code>${esc(m.vba)}</code></p>` : ""}</dd>`);
    }
    out.push(`</dl>`);
  }
  out.push(`<p class="src"><a href="${REPO}/blob/main/crates/ras-compiler/stdlib/${u.file}#L${u.line}">${esc(u.file)}</a></p>`);
  out.push(`</section>`);
  return out.join("\n");
}

// ------------------------------------------------------------------ markdown

function highlight(code, lang) {
  const l = { typescript: "typescript", ts: "typescript", ras: "typescript", js: "javascript", json: "json", toml: "ini", vba: "vbnet", vb: "vbnet", sh: "bash", bash: "bash", powershell: "powershell", ps1: "powershell", html: "xml", xml: "xml" }[lang];
  if (l) return hljs.highlight(code, { language: l }).value;
  return esc(code);
}

function slug(text) {
  return text
    .replace(/<[^>]+>/g, "")
    .replace(/&[a-z]+;/g, "")
    .trim()
    .toLowerCase()
    .replace(/[\s　]+/g, "-")
    .replace(/[!"#$%&'()*+,./:;<=>?@[\\\]^`{|}~（）「」『』、。・：？！§]/g, "");
}

const copied = new Set();
const linkChecks = []; // [where, fromPage, targetPage, anchor]

/** Markdown to HTML. from: the page path the HTML is for; src: the file the Markdown is in (for relative links). */
function md(text, { from, src = path.join(L.dir, from.slice(L.prefix.length) + ".md"), toc = null } = {}) {
  const ids = new Set();
  const marked = new Marked({
    gfm: true,
    renderer: {
      heading({ tokens, depth }) {
        const html = this.parser.parseInline(tokens);
        let id = slug(html) || "h";
        for (let i = 2; ids.has(id); i++) id = slug(html) + "-" + i;
        ids.add(id);
        if (toc && depth <= 3 && depth >= 2) toc.push({ depth, id, html: html.replace(/<a [^>]*>|<\/a>/g, "") });
        return `<h${depth} id="${id}"><a class="self" href="#${id}">${html}</a></h${depth}>\n`;
      },
      code({ text, lang }) {
        const l = (lang ?? "").split(/\s+/)[0];
        return `<pre class="code"><code class="lang-${esc(l)}">${highlight(text, l)}</code></pre>\n`;
      },
      link({ href, title, tokens }) {
        const inner = this.parser.parseInline(tokens);
        return `<a href="${esc(fixHref(href, from, src))}"${title ? ` title="${esc(title)}"` : ""}>${inner}</a>`;
      },
      image({ href, title, text }) {
        return `<img src="${esc(fixHref(href, from, src, true))}" alt="${esc(text)}"${title ? ` title="${esc(title)}"` : ""}>`;
      },
      html({ text }) {
        return text.replace(/(src|href)="([^"]+)"/g, (a, k, v) => `${k}="${esc(fixHref(v, from, src, k === "src"))}"`);
      },
    },
  });
  return autolink(marked.parse(text), from);
}

/** `/playground/#code=…` → `/playground/?lang=en#code=…` (the playground in English). */
function playgroundEn(href) {
  const i = href.indexOf("#");
  const [p, hash] = i < 0 ? [href, ""] : [href.slice(0, i), href.slice(i)];
  if (/[?&]lang=/.test(p)) return href;
  return p + (p.includes("?") ? "&" : "?") + "lang=en" + hash;
}

/** Links of the Markdown: other pages of the site, the playground, files of the repository (to GitHub), images (copied). */
function fixHref(href, from, src, image = false) {
  if (/^([a-z]+:|#|\/\/)/i.test(href)) return href;
  const base = path.posix.relative(path.posix.dirname(from), ".") || ".";
  // `/playground/` (with `#code=…`): the playground published next to the site (from the
  // English pages with `?lang=en`).
  if (href.startsWith("/playground/")) return base + (L.code === "en" ? playgroundEn(href) : href);
  const [p, hash] = href.split("#");
  let abs = path.resolve(path.dirname(src), decodeURI(p));
  if (rel(abs).startsWith("..")) {
    problem(rel(src), `リンク先がリポジトリの外: ${href}`);
    return href;
  }
  // A page of the site, by its file or by the file it shows (source:); in English also by the
  // Japanese page's files (the links of a page shown untranslated).
  for (const pg of L.pages.values()) {
    if ([pg.file, pg.srcFile, pg.jaFile, pg.jaSrcFile].includes(abs)) {
      linkChecks.push([rel(src), from, pg.out, hash, L.pages.get(from.slice(L.prefix.length))?.fallback]);
      return pageHref(from, pg.out) + (hash ? "#" + hash : "");
    }
  }
  // The English pages name the images (and other files) of docs/site by the same relative paths.
  if (L.code === "en" && !fs.existsSync(abs) && abs.startsWith(SITE_EN + path.sep)) abs = path.join(SITE, path.relative(SITE_EN, abs));
  const r = rel(abs);
  if (!fs.existsSync(abs)) problem(rel(src), `リンク先がない: ${href}`);
  if (image) {
    const dest = "files/" + r;
    if (!copied.has(r)) {
      copied.add(r);
      fs.mkdirSync(path.dirname(path.join(OUT, dest)), { recursive: true });
      fs.copyFileSync(abs, path.join(OUT, dest));
    }
    return path.posix.relative(path.posix.dirname(from), dest);
  }
  const kind = fs.existsSync(abs) && fs.statSync(abs).isDirectory() ? "tree" : "blob";
  return `${REPO}/${kind}/main/${r}${hash ? "#" + hash : ""}`;
}

/** `fs.readText` / `range.lastRow`-like inline code that names an entry links to it. */
function autolink(html, from) {
  const parts = html.split(/(<a\b[\s\S]*?<\/a>|<pre\b[\s\S]*?<\/pre>|<h\d\b[\s\S]*?<\/h\d>)/);
  return parts
    .map((part, i) => {
      if (i % 2) return part;
      return part.replace(/<code>([^<]+)<\/code>/g, (all, c) => {
        const r = resolveRef(c.replace(/&amp;/g, "&").trim());
        if (!r) return all;
        const h = unitHref(r[0], from, r[1]);
        return h ? `<a class="api-link" href="${h}">${all}</a>` : all;
      });
    })
    .join("");
}

// ------------------------------------------------------------------ compile the code blocks

/** The `typescript` blocks of a Markdown file (`typescript nocheck` is not compiled). */
function codeBlocks(file) {
  const text = fs.readFileSync(file, "utf8").replace(/\r\n/g, "\n");
  const blocks = [];
  const re = /^```(typescript|ras)(?![\w-])([^\n]*)\n([\s\S]*?)^```/gm;
  for (let m; (m = re.exec(text)); ) {
    if (/\bnocheck\b/.test(m[2])) continue;
    const line = text.slice(0, m.index).split("\n").length + 1;
    blocks.push({ file, line, code: m[3] });
  }
  return blocks;
}

/**
 * Compiles the blocks of each page as one project, as the cheat sheet's test does
 * (crates/ras/tests/offline.rs): a block that starts with `// src/<名前>.ras`, `// objects/Sheet1.ras`
 * or `// test/…` is that file, `// forms/<名前>.ras` a form's code-behind (with a design of the
 * controls the examples use), the others `src/blockN.ras`.
 */
async function checkCode() {
  const pkg = path.join(ROOT, "web/pkg/ras_wasm.js");
  if (!fs.existsSync(pkg)) {
    problem("web/pkg", "コンパイラーの wasm がない（web で npm run wasm）。コード例を検査できない");
    return 0;
  }
  const { compile, initSync } = await import(pkg);
  initSync({ module: fs.readFileSync(path.join(ROOT, "web/pkg/ras_wasm_bg.wasm")) });
  let count = 0;
  const all = [...LANGS.ja.pages.values(), ...LANGS.en.pages.values()];
  for (const file of new Set(all.filter((p) => p.check).map((p) => p.srcFile))) {
    const blocks = codeBlocks(file);
    count += blocks.length;
    const files = [];
    const where = new Map();
    blocks.forEach((b, i) => {
      let p;
      const named = /^\/\/ ((?:src|objects)\/[\w/]+\.ras)/.exec(b.code);
      const form = /^\/\/ forms\/(\w+)\.ras/.exec(b.code);
      if (/^\/\/ test\//.test(b.code)) p = `test/block${i}.test.ras`;
      else if (named) p = named[1];
      else if (form) {
        p = `forms/${form[1]}.ras`;
        files.push({
          path: `forms/${form[1]}.form.json`,
          text: JSON.stringify({
            schemaVersion: 1,
            kind: "ras.userform",
            basis: "designer",
            form: { name: form[1], caption: form[1], width: 240, height: 140 },
            controls: [
              { id: "n", name: "txtName", type: "TextBox", left: 12, top: 12 },
              { id: "o", name: "btnOK", type: "CommandButton", left: 12, top: 48 },
              { id: "c", name: "btnCancel", type: "CommandButton", left: 96, top: 48 },
              { id: "p", name: "pbWork", type: "ProgressBar", left: 12, top: 80, width: 216 },
              { id: "f", name: "fpBook", type: "FilePicker", left: 12, top: 110, width: 216 },
            ],
          }),
        });
      } else p = `src/block${i}.ras`;
      if (where.has(p)) problem(`${rel(b.file)}:${b.line}`, `${p} のコード例が 2 つある`);
      where.set(p, b);
      files.push({ path: p, text: b.code });
    });
    if (!blocks.length) continue;
    const toml = '[project]\nname = "Docs"\nworkbook = "Book.xlsx"\n';
    const out = JSON.parse(compile(JSON.stringify({ files, toml, sheets: ["Sheet1", "Sheet2"], js: false })));
    if (out.error) problem(rel(file), out.error);
    for (const d of out.diagnostics ?? []) {
      if (d.severity !== "error" && d.severity !== "warning") continue;
      // (The bundled libraries' own diagnostics are not the examples'.)
      const b = where.get(d.path);
      if (b) problem(`${rel(b.file)}:${b.line + d.line}`, `${d.code ?? ""} ${d.message}`.trim());
    }
  }
  return count;
}

// ------------------------------------------------------------------ layout

const CSS = fs.readFileSync(path.join(import.meta.dirname, "site.css"), "utf8");
const JS = fs.readFileSync(path.join(import.meta.dirname, "site.js"), "utf8");
// Versions in the URLs, so that a browser does not use a cached old file with a new page.
const ver = (s) => crypto.createHash("sha256").update(s).digest("hex").slice(0, 10);
const CSS_VER = ver(CSS);
const JS_VER = ver(JS);
const ICON = "editors/vscode/images/icon.png";

/** The published URL of a page of a language (`index` is the directory). */
const pageUrl = (lang, p) => SITE_URL + LANGS[lang].prefix + (p === "index" ? "" : p + ".html");

/**
 * The language a visitor gets: the one they chose with the switch (localStorage `ras-lang`), or
 * else Japanese when the browser's first language is Japanese and English otherwise. A page in
 * the other language goes to its counterpart, in the browser only (crawlers are left alone).
 */
function langRedirect(lang, other, home) {
  const code = `(function () {
  try {
    if (/bot|crawl|spider|slurp|lighthouse/i.test(navigator.userAgent)${home && lang === "ja" ? " || /^#code=/.test(location.hash)" : ""}) return;
    var chosen = null;
    try { chosen = localStorage.getItem("ras-lang"); } catch (e) {}
    var first = (navigator.languages && navigator.languages[0]) || navigator.language || "";
    var want = chosen === "ja" || chosen === "en" ? chosen : /^ja\\b/i.test(first) ? "ja" : "en";
    if (want !== ${JSON.stringify(lang)}) location.replace(${JSON.stringify(other)} + location.hash);
  } catch (e) {}
})();`;
  return `<script>${code}</script>\n`;
}

function layout(pg, content, toc) {
  const t = L.t;
  const to = (p) => pageHref(pg.out, L.prefix + p);
  const navHtml = nav
    .map(
      (sec) =>
        `<h2>${esc(L.code === "en" ? sectionsEn[sec.title] ?? sec.title : sec.title)}</h2><ul>${sec.pages
          .filter((p) => L.pages.has(p))
          .map((p) => `<li${p === pg.path ? ' class="current"' : ""}><a href="${to(p)}">${esc(L.pages.get(p).title)}</a></li>`)
          .join("")}</ul>`,
    )
    .join("");
  const tocHtml = toc.length
    ? `<nav class="toc" aria-label="${esc(t.toc)}"><h2>${esc(t.toc)}</h2><ul>${toc
        .map((x) => `<li class="d${x.depth}"><a href="#${esc(x.id)}">${x.html}</a></li>`)
        .join("")}</ul></nav>`
    : "";
  // root: the top of the site (the files, the playground); base: the top of this language's pages.
  const root = path.posix.relative(path.posix.dirname(pg.out), ".") || ".";
  const base = path.posix.relative(path.posix.dirname(pg.out), L.prefix || ".") || ".";
  const home = pg.path === "index";
  const title = home ? t.homeTitle : `${pg.title} - RAS`;
  const otherLang = L.code === "ja" ? "en" : "ja";
  const otherOut = LANGS[otherLang].prefix + pg.path;
  const otherHref = home ? path.posix.relative(path.posix.dirname(pg.out), LANGS[otherLang].prefix || ".") + "/" : pageHref(pg.out, otherOut);
  // Old links to the playground (https://cool0707.github.io/ras/#code=…) open it at its new place.
  const redirect = home && L.code === "ja" ? `<script>if (/^#code=/.test(location.hash)) location.replace("playground/" + location.hash);</script>\n` : "";
  const alternates = [
    `<link rel="alternate" hreflang="ja" href="${pageUrl("ja", pg.path)}">`,
    `<link rel="alternate" hreflang="en" href="${pageUrl("en", pg.path)}">`,
    `<link rel="alternate" hreflang="x-default" href="${pageUrl("en", pg.path)}">`,
  ].join("\n");
  const notice = pg.fallback ? `<p class="note untranslated">${esc(t.untranslated)}</p>\n` : "";
  const body = pg.fallback ? `<div lang="ja">\n${content}\n</div>` : content;
  return `<!doctype html>
<html lang="${L.code}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
${redirect}${langRedirect(L.code, otherHref, home)}<title>${esc(title)}</title>
${pg.description ? `<meta name="description" content="${esc(pg.description)}">` : ""}
<link rel="canonical" href="${pageUrl(L.code, pg.path)}">
${alternates}
<link rel="icon" href="${root}/files/${ICON}">
<link rel="stylesheet" href="${root}/site.css?v=${CSS_VER}">
</head>
<body${home ? ' class="home"' : ""}>
<header class="top">
  <button class="menu" aria-label="${esc(t.menu)}" aria-expanded="false">☰</button>
  <a class="brand" href="${to("index")}"><img src="${root}/files/${ICON}" alt=""><span>RAS</span></a>
  <div class="search"><input type="search" placeholder="${esc(t.searchPlaceholder)}" aria-label="${esc(t.search)}" autocomplete="off"><ul class="results" hidden></ul></div>
  <a class="gh" href="${root}/playground/${L.code === "en" ? "?lang=en" : ""}">${esc(t.playground)}</a>
  <a class="lang-switch" href="${otherHref}" hreflang="${otherLang}" lang="${otherLang}" data-lang="${otherLang}" title="${esc(t.otherLabel)}">${esc(t.other)}</a>
  <a class="gh2" href="${REPO}">GitHub</a>
</header>
<div class="wrap">
<nav class="side" aria-label="${esc(t.navLabel)}">${navHtml}</nav>
<main>
${home ? "" : `<p class="crumb">${esc(pg.section)}</p>\n<h1>${esc(pg.title)}</h1>\n`}${notice}${body}
<footer><a href="${REPO}/edit/main/${rel(pg.srcFile)}">${esc(t.edit)}</a></footer>
</main>
${tocHtml}
</div>
<script>window.RAS_BASE = ${JSON.stringify(base)};</script>
<script src="${base}/search.js"></script>
<script src="${root}/site.js?v=${JS_VER}"></script>
</body>
</html>
`;
}

// ------------------------------------------------------------------ build

fs.rmSync(OUT, { recursive: true, force: true });
fs.mkdirSync(OUT, { recursive: true });
fs.mkdirSync(path.dirname(path.join(OUT, "files", ICON)), { recursive: true });
fs.copyFileSync(path.join(ROOT, ICON), path.join(OUT, "files", ICON));
copied.add(ICON);
fs.writeFileSync(path.join(OUT, "site.css"), CSS);
fs.writeFileSync(path.join(OUT, "site.js"), JS);
fs.writeFileSync(path.join(OUT, ".nojekyll"), "");
// The playground was at the top of the site (its service worker at /ras/sw.js): this one
// takes the old one's place and removes itself, so that it does not stay on the site's pages.
fs.writeFileSync(
  path.join(OUT, "sw.js"),
  `// The playground moved to playground/: the service worker it registered here removes itself.
self.addEventListener("install", () => self.skipWaiting());
self.addEventListener("activate", (event) => event.waitUntil(self.registration.unregister()));
`,
);

const playground = opt("--playground");
if (typeof playground === "string") {
  const dir = path.resolve(ROOT, playground);
  if (!fs.existsSync(path.join(dir, "index.html"))) problem(playground, "プレイグラウンドの index.html がない（web で npm run build）");
  else fs.cpSync(dir, path.join(OUT, "playground"), { recursive: true });
}

const pageIds = new Map(); // output path ("en/api/fs") -> ids
for (const lang of Object.values(LANGS)) {
  L = lang;
  const t = L.t;
  const search = [];
  for (const pg of L.pages.values()) {
    const pgUnits = pages.get(pg.path).units;
    const toc = [];
    const parts = pg.body.split(/^<!-- api -->$/m);
    let content = md(parts[0], { from: pg.out, src: pg.srcFile, toc });
    let apiHtml = "";
    if (pgUnits.length) {
      toc.push({ depth: 2, id: "api", html: esc(t.reference) });
      // Many entries (the Excel object model): only the types in the outline.
      const many = pgUnits.length > 40;
      for (const u of pgUnits) if (!many || ["interface", "class"].includes(u.kind)) toc.push({ depth: 3, id: u.id, html: esc(u.title) });
      apiHtml = `<h2 id="api"><a class="self" href="#api">${esc(t.reference)}</a></h2>\n` + pgUnits.map((u) => renderUnit(u, pg.out)).join("\n");
      for (const u of pgUnits) {
        search.push({ t: u.title, k: t.kind[u.kind], u: `${pg.path}.html#${u.id}` });
        if (u.vba) search.push({ t: u.vba, k: `VBA → ${u.title}`, u: `${pg.path}.html#${u.id}` });
        for (const m of u.members.values()) {
          if (["()", "new", "[]"].includes(m.name)) continue;
          search.push({ t: `${u.title}.${m.name}`, k: u.kind === "enum" ? t.constant : t.member, u: `${pg.path}.html#${u.id}.${m.name}` });
          if (u.kind === "enum") search.push({ t: m.name, k: u.title, u: `${pg.path}.html#${u.id}.${m.name}` });
        }
      }
    }
    if (parts.length > 1) {
      // Headings after the marker come after the entries in the outline.
      const rest = [];
      content += apiHtml + md(parts[1], { from: pg.out, src: pg.srcFile, toc: rest });
      toc.push(...rest);
    } else content += apiHtml;
    search.push({ t: pg.title, k: t.page, u: `${pg.path}.html` });
    for (const h of toc) if (h.id !== "api" && !units.has(h.id)) search.push({ t: h.html.replace(/<[^>]+>/g, ""), k: pg.title, u: `${pg.path}.html#${h.id}` });
    const html = layout(pg, content, toc);
    pageIds.set(pg.out, new Set([...html.matchAll(/\bid="([^"]+)"/g)].map((m) => m[1].replace(/&quot;/g, '"').replace(/&amp;/g, "&"))));
    const dest = path.join(OUT, pg.out + ".html");
    fs.mkdirSync(path.dirname(dest), { recursive: true });
    fs.writeFileSync(dest, html);
  }
  fs.mkdirSync(path.join(OUT, L.prefix), { recursive: true });
  fs.writeFileSync(path.join(OUT, L.prefix, "search.js"), `window.RAS_SEARCH = ${JSON.stringify(search)};\n`);
}

for (const [where, , to, hash, fromUntranslated] of linkChecks) {
  if (!hash || pageIds.get(to)?.has(decodeURIComponent(hash))) continue;
  // A Japanese page shown in English links with the Japanese headings' anchors (and the
  // English pages link to the English headings of a page not translated yet).
  const toUntranslated = to.startsWith("en/") && LANGS.en.pages.get(to.slice(3))?.fallback;
  if (fromUntranslated || toUntranslated) warning(where, `（英語のサイトで、翻訳されていないページ）${to} に #${hash} がない`);
  else problem(where, `${to} に #${hash} がない`);
}

const nblocks = await checkCode();

if (warnings.length) console.warn([...new Set(warnings)].map((w) => "warning: " + w).join("\n"));
if (problems.length) {
  console.error([...new Set(problems)].map((p) => "error: " + p).join("\n"));
  console.error(`\n${new Set(problems).size} 件の問題があります`);
  process.exit(1);
}
const translated = [...LANGS.en.pages.values()].filter((p) => !p.fallback).length;
console.log(`${pages.size} ページ（英語 ${translated} ページ）、API ${units.size} 件、コード例 ${nblocks} 個を検査 → ${rel(OUT)}/`);

if (opt("--serve")) {
  const port = typeof opt("--serve") === "string" ? Number(opt("--serve")) : 8080;
  const types = { ".html": "text/html; charset=utf-8", ".css": "text/css", ".js": "text/javascript", ".png": "image/png", ".wasm": "application/wasm", ".json": "application/json", ".ttf": "font/ttf" };
  http
    .createServer((req, res) => {
      let p = decodeURIComponent(new URL(req.url, "http://x").pathname);
      if (p.endsWith("/")) p += "index.html";
      const f = path.join(OUT, path.normalize(p));
      if (!f.startsWith(OUT) || !fs.existsSync(f) || fs.statSync(f).isDirectory()) return res.writeHead(404).end("not found");
      res.writeHead(200, { "content-type": types[path.extname(f)] ?? "application/octet-stream" }).end(fs.readFileSync(f));
    })
    .listen(port, () => console.log(`http://localhost:${port}/`));
}
