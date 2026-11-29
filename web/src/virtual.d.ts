declare module "virtual:samples" {
    type Files = { path: string; text: string }[];
    /** The edits (`editBook`) that make the sample's workbook from a new one; null: an empty workbook. */
    type BookOps = unknown[] | null;
    /** `title` / `files` / `book`: the Japanese sample; `en`: the English one (scripts/build.mjs). */
    const samples: { id: string; title: string; files: Files; book: BookOps; en: { title: string; files: Files; book: BookOps } }[];
    export default samples;
}

// Node modules the VS Code extension's modules import, which the page bundles with the
// browser's (scripts/build.mjs).
declare module "node:crypto" {
    export function randomUUID(): string;
}
declare module "path" {
    import path = require("path-browserify");
    export = path;
}

/** An id of the build (scripts/build.mjs), put on the files the page loads. */
declare const RAS_BUILD: string;
