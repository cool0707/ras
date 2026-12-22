// The workbooks opened lately (RAS on web's home, as Excel's): those opened with a handle (File
// System Access API: the open dialog, the system's file handler, saved as) are kept with it in
// IndexedDB, so that a click opens one again (the browser asks again to read it, if it has to).
// (A database of its own: the pages of the earlier versions the site keeps open `ras-web` at
// version 1, which a store added there would break.)

export interface Recent {
    name: string;
    handle: FileSystemFileHandle;
    /** When it was last opened (ms). */
    at: number;
}

const DB = "ras-web-recent";
const STORE = "recent";
/** How many are kept. */
const KEEP = 30;

function db(): Promise<IDBDatabase> {
    return new Promise((resolve, reject) => {
        const open = indexedDB.open(DB, 1);
        open.onupgradeneeded = () => open.result.createObjectStore(STORE, { autoIncrement: true });
        open.onsuccess = () => resolve(open.result);
        open.onerror = () => reject(open.error);
    });
}

async function all(d: IDBDatabase): Promise<{ key: IDBValidKey; value: Recent }[]> {
    return new Promise((resolve, reject) => {
        const out: { key: IDBValidKey; value: Recent }[] = [];
        const req = d.transaction(STORE).objectStore(STORE).openCursor();
        req.onsuccess = () => {
            const c = req.result;
            if (!c) return resolve(out);
            out.push({ key: c.key, value: c.value as Recent });
            c.continue();
        };
        req.onerror = () => reject(req.error);
    });
}

function write(d: IDBDatabase, act: (s: IDBObjectStore) => void): Promise<void> {
    return new Promise((resolve, reject) => {
        const tx = d.transaction(STORE, "readwrite");
        act(tx.objectStore(STORE));
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
    });
}

/** The workbooks opened lately, the last first. */
export async function recentBooks(): Promise<Recent[]> {
    try {
        const d = await db();
        const list = (await all(d)).map((e) => e.value).sort((a, b) => b.at - a.at);
        d.close();
        return list;
    } catch {
        return [];
    }
}

/** The workbook of `handle` opened now: first in the list (the same file is kept once). */
export async function addRecent(handle: FileSystemFileHandle): Promise<void> {
    try {
        const d = await db();
        const list = (await all(d)).sort((a, b) => b.value.at - a.value.at);
        const drop: IDBValidKey[] = [];
        for (const e of list) if (await same(e.value.handle, handle)) drop.push(e.key);
        const kept = list.filter((e) => !drop.includes(e.key));
        for (const e of kept.slice(KEEP - 1)) drop.push(e.key);
        await write(d, (s) => {
            for (const k of drop) s.delete(k);
            s.add({ name: handle.name, handle, at: Date.now() } satisfies Recent);
        });
        d.close();
    } catch {
        // (Then it is not in the list.)
    }
}

/** The workbook of `handle` taken out of the list. */
export async function removeRecent(handle: FileSystemFileHandle): Promise<void> {
    try {
        const d = await db();
        const drop: IDBValidKey[] = [];
        for (const e of await all(d)) if (await same(e.value.handle, handle)) drop.push(e.key);
        await write(d, (s) => {
            for (const k of drop) s.delete(k);
        });
        d.close();
    } catch {
        // (Then it stays.)
    }
}

async function same(a: FileSystemFileHandle, b: FileSystemFileHandle): Promise<boolean> {
    try {
        return await a.isSameEntry(b);
    } catch {
        return false;
    }
}

type Permission = "granted" | "denied" | "prompt";
type Permissions = {
    queryPermission?(d: { mode: "read" }): Promise<Permission>;
    requestPermission?(d: { mode: "read" }): Promise<Permission>;
};

/** Whether the page may read the file or the folder again (`ask`: asked, which has to be right after a click). */
export async function mayRead(handle: FileSystemHandle, ask = true): Promise<boolean> {
    const h = handle as unknown as Permissions;
    if (typeof h.queryPermission !== "function") return true;
    if ((await h.queryPermission({ mode: "read" })) === "granted") return true;
    if (!ask || typeof h.requestPermission !== "function") return false;
    return (await h.requestPermission({ mode: "read" })) === "granted";
}

/** When it was opened, as Excel's home says it: today's and yesterday's with the time, this year's without the year. */
export function whenOpened(at: number, ja: boolean, now = new Date()): string {
    const d = new Date(at);
    const locale = ja ? "ja-JP" : "en-US";
    const time = d.toLocaleTimeString(locale, { hour: "2-digit", minute: "2-digit" });
    const day = (x: Date) => new Date(x.getFullYear(), x.getMonth(), x.getDate()).getTime();
    const days = Math.round((day(now) - day(d)) / 86_400_000);
    if (days === 0) return ja ? `今日の ${time}` : `Today, ${time}`;
    if (days === 1) return ja ? `昨日の ${time}` : `Yesterday, ${time}`;
    if (d.getFullYear() === now.getFullYear()) return d.toLocaleDateString(locale, { month: "long", day: "numeric" });
    return d.toLocaleDateString(locale, { year: "numeric", month: "long", day: "numeric" });
}
