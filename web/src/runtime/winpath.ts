// The program's paths in the browser are Windows paths, as in Excel (`C:\project\Book.xlsm`,
// `C:\files\report.xlsx`): RAS's `path` and the programs join with `\`. The files are kept by
// `MemFs` under POSIX paths (`/project/Book.xlsm`); a path the program gives is taken in either
// form (`toPosix`), and the paths it is given are of this form (`toWin`).

import * as posix from "path-browserify";

/** The drive the program's paths are on. */
export const DRIVE = "C:";

/** A path of the program as `MemFs` keeps it: `\` as `/`, without its drive (`C:\a\b` → `/a/b`). */
export function toPosix(p: string): string {
    let s = String(p).replace(/\\/g, "/");
    if (/^[A-Za-z]:/.test(s)) s = s.slice(2) || "/";
    return s;
}

/** A path of `MemFs` as the program sees it (`/a/b` → `C:\a\b`; a relative path keeps no drive). */
export function toWin(p: string): string {
    const s = String(p);
    if (s.startsWith("/")) return DRIVE + s.replace(/\//g, "\\");
    return s.replace(/\//g, "\\");
}

/** Node's `path.win32`, as much of it as the run time uses, over `path-browserify` (`cwd`: the current folder, POSIX). */
export function win32Path(cwd: () => string) {
    const abs = (p: string) => toPosix(p).startsWith("/");
    const back = (p: string, absolute: boolean) => (absolute ? toWin(p) : p.replace(/\//g, "\\"));
    const win = {
        sep: "\\",
        delimiter: ";",
        isAbsolute: (p: string) => abs(p),
        normalize: (p: string) => back(posix.normalize(toPosix(p)), abs(p)),
        join: (...parts: string[]) => {
            const joined = posix.join(...parts.map(toPosix));
            return back(joined, joined.startsWith("/"));
        },
        resolve: (...parts: string[]) => toWin(posix.resolve(cwd(), ...parts.map(toPosix))),
        relative: (from: string, to: string) => posix.relative(posix.resolve(cwd(), toPosix(from)), posix.resolve(cwd(), toPosix(to))).replace(/\//g, "\\"),
        dirname: (p: string) => back(posix.dirname(toPosix(p)), abs(p)),
        basename: (p: string, ext?: string) => posix.basename(toPosix(p), ext),
        extname: (p: string) => posix.extname(toPosix(p)),
        parse: (p: string) => {
            const q = posix.parse(toPosix(p));
            const absolute = abs(p);
            return { root: absolute ? `${DRIVE}\\` : "", dir: back(q.dir, absolute), base: q.base, ext: q.ext, name: q.name };
        },
        format: (o: { root?: string; dir?: string; base?: string; name?: string; ext?: string }) => {
            const base = o.base || `${o.name || ""}${o.ext || ""}`;
            const dir = o.dir || o.root || "";
            if (!dir) return base;
            return dir.endsWith("\\") ? dir + base : `${dir}\\${base}`;
        },
        toNamespacedPath: (p: string) => p,
        posix,
        win32: undefined as unknown,
    };
    win.win32 = win;
    return win;
}
