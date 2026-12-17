// The files of a worker shared with the workers it starts (another Excel the program started,
// `CreateObject("Excel.Application")`): as on Windows, where Excels see the same files. The
// starting worker's `MemFs` keeps them and answers (`fsHandler`); the started one's `SharedFs`
// asks it for each, but for its own program (the debug build, which it has a copy of).

import { Buffer } from "buffer";
import { Caller } from "./channel";
import { MemFs } from "./memfs";

/** The methods of `MemFs` that go to the files that are shared. */
const METHODS = [
    "existsSync",
    "statSync",
    "lstatSync",
    "readFileSync",
    "writeFileSync",
    "appendFileSync",
    "mkdirSync",
    "mkdtempSync",
    "readdirSync",
    "unlinkSync",
    "rmdirSync",
    "rmSync",
    "renameSync",
    "copyFileSync",
    "cpSync",
    "openSync",
    "writeSync",
    "fstatSync",
    "closeSync",
    "accessSync",
] as const;

type Request = { m: string; args: unknown[] };

/** A value of `MemFs` as it goes to the other worker: its stats and directory entries as plain data. */
function plain(v: unknown): unknown {
    if (v instanceof Uint8Array) return new Uint8Array(v);
    if (Array.isArray(v)) return v.map(plain);
    if (v && typeof v === "object" && typeof (v as { isDirectory?: unknown }).isDirectory === "function") {
        const o = v as { isDirectory(): boolean; isFile(): boolean; name?: string; parentPath?: string; size?: number; mtimeMs?: number };
        if (typeof o.name === "string") return { $dirent: { name: o.name, dir: o.isDirectory(), parentPath: o.parentPath } };
        return { $stats: { dir: o.isDirectory(), size: o.size ?? 0, mtimeMs: o.mtimeMs ?? 0 } };
    }
    return v;
}

/** The stats and directory entries of a value from the other worker, as `MemFs` gives them. */
function revive(v: unknown): unknown {
    if (Array.isArray(v)) return v.map(revive);
    if (v instanceof Uint8Array) return Buffer.from(v);
    if (v && typeof v === "object") {
        const d = (v as { $dirent?: { name: string; dir: boolean; parentPath: string } }).$dirent;
        if (d) return { name: d.name, parentPath: d.parentPath, isFile: () => !d.dir, isDirectory: () => d.dir, isSymbolicLink: () => false };
        const s = (v as { $stats?: { dir: boolean; size: number; mtimeMs: number } }).$stats;
        if (s) {
            const time = new Date(s.mtimeMs);
            return {
                size: s.size,
                mtimeMs: s.mtimeMs,
                mtime: time,
                ctime: time,
                atime: time,
                birthtime: time,
                mode: s.dir ? 0o40755 : 0o100644,
                isFile: () => !s.dir,
                isDirectory: () => s.dir,
                isSymbolicLink: () => false,
            };
        }
    }
    return v;
}

/** What the starting worker answers the started one's requests of its files with. */
export function fsHandler(fs: MemFs): (request: unknown) => unknown {
    return (request) => {
        const { m, args } = request as Request;
        if (!(METHODS as readonly string[]).includes(m)) throw new Error(`fs.${m}?`);
        const f = (fs as unknown as Record<string, (...a: unknown[]) => unknown>)[m];
        return plain(f(...args));
    };
}

/**
 * The files of a worker started by another (`fsHandler` answers): all but those under `own`
 * (its program), which it keeps itself.
 */
export class SharedFs extends MemFs {
    constructor(caller: Caller, own: string, cwd: string) {
        super(cwd);
        const self = this as unknown as Record<string, (...a: unknown[]) => unknown>;
        for (const m of METHODS) {
            const local = self[m];
            self[m] = (...args: unknown[]) => {
                const first = args[0];
                if (typeof first === "string" || first instanceof URL) {
                    const a = this.abs(first);
                    if (a === own || a.startsWith(`${own}/`)) return local(...args);
                }
                // (A Buffer goes as its bytes.)
                const sent = args.map((x) => (x instanceof Uint8Array ? new Uint8Array(x) : x instanceof URL ? x.pathname : x));
                return revive(caller.call({ m, args: sent }));
            };
        }
    }
}
