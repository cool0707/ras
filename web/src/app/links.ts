// The links of a workbook to files (RAS on web, spec §14.10.11): the file a link's address names,
// as the paths of the program have it (`/files/report.xlsx`), and the place in it.

import * as posix from "path-browserify";
import { toPosix } from "../runtime/winpath";

/** The file a link goes to. */
export interface LinkedFile {
    /** Its path (POSIX, without its drive: `/files/report.xlsx`). */
    path: string;
    name: string;
    /** The place in it (`Sheet1!$A$1`, a name), "" for none. */
    place: string;
}

/** Whether RAS on web opens a file of this name. */
export const isWorkbook = (name: string) => /\.(xls[xm]|xltm)$/i.test(name);

/** The place without the workbook it names: `'[report.xlsx]Sheet 1'!$A$1` (`Range.Address(External:=True)`) → `'Sheet 1'!$A$1`. */
function withoutBook(place: string): string {
    return place.replace(/^#/, "").replace(/^('?)(?:[^'![\]]|'')*\[[^\]]+\](?=[^!]*!)/, "$1");
}

/** The file of a link's address (`C:\files\a.xlsx`, `file:///C:/files/a.xlsx`, or one relative to the workbook's folder `dir`) and of the place in it (`sub`, or after the address's `#`). */
export function linkedFile(address: string, sub: string, dir = "/project"): LinkedFile {
    let to = address;
    let place = sub;
    // (A file's name may have a `#` too: only what comes after an extension is a place.)
    const m = place ? null : /^(.*\.xl[a-z]{1,2})#(.+)$/i.exec(to);
    if (m) [, to, place] = m;
    const url = /^file:/i.test(to);
    // (`file:///C:/a`, and `file://server/share/a`.)
    if (url) to = to.replace(/^file:(?:\/\/\/(?=[a-z]:))?/i, "");
    if (/%[0-9a-f]{2}/i.test(to) && (url || !/^[a-z]:/i.test(to))) {
        try {
            to = decodeURIComponent(to);
        } catch {
            // (A `%` of the name.)
        }
    }
    const path = posix.resolve(dir, toPosix(to));
    return { path, name: posix.basename(path), place: withoutBook(place) };
}
