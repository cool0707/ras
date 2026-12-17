// The folders of the user's that the macros use (RAS on web, spec §14.10.11): a folder chosen in
// a folder dialog of the program with `showDirectoryPicker` (Chrome, Edge) is kept with where the
// program sees it (`/files/<name>`), and the files the program writes there are written into it
// (`writeBack`). The last one chosen is remembered (IndexedDB; a handle keeps there), so that it
// can be chosen again without the picker: in the app installed (PWA), Chrome lets the permission
// to edit it be kept ("Allow on every visit"), and it is used again without asking.

/** A folder of the user's: where the program sees it (POSIX, `/files/<name>`), its handle. */
interface Mount {
    path: string;
    handle: FileSystemDirectoryHandle;
}

const mounts = new Map<string, Mount>();

/** The folder chosen, where the program sees it (`/files/<name>`): the files written under it are written into it. */
export function mount(path: string, handle: FileSystemDirectoryHandle) {
    mounts.set(path, { path, handle });
}

/** The folders forgotten (another workbook opened). */
export function unmountAll() {
    mounts.clear();
}

type Permission = "granted" | "denied" | "prompt";
type Permissions = {
    queryPermission?(d: { mode: "read" | "readwrite" }): Promise<Permission>;
    requestPermission?(d: { mode: "read" | "readwrite" }): Promise<Permission>;
};

/** Whether the page may edit the folder (asking when `ask`: it has to be right after a click). */
export async function mayEdit(handle: FileSystemDirectoryHandle, ask: boolean): Promise<boolean> {
    const h = handle as unknown as Permissions;
    if (typeof h.queryPermission !== "function") return true;
    if ((await h.queryPermission({ mode: "readwrite" })) === "granted") return true;
    if (!ask || typeof h.requestPermission !== "function") return false;
    return (await h.requestPermission({ mode: "readwrite" })) === "granted";
}

/**
 * Writes a file the program wrote at `path` (POSIX) into the folder of the user's it is in.
 * `none`: it is in none; `denied`: the page may not edit the folder (any more); `failed`: it
 * could not be written (the error).
 */
export async function writeBack(path: string, bytes: Uint8Array): Promise<{ result: "written" | "none" | "denied"; folder?: string } | { result: "failed"; folder: string; error: string }> {
    let found: Mount | null = null;
    for (const m of mounts.values()) if (path.startsWith(`${m.path}/`) && (!found || m.path.length > found.path.length)) found = m;
    if (!found) return { result: "none" };
    const folder = found.handle.name;
    if (!(await mayEdit(found.handle, false))) return { result: "denied", folder };
    try {
        const parts = path.slice(found.path.length + 1).split("/");
        let dir = found.handle;
        for (const p of parts.slice(0, -1)) dir = await dir.getDirectoryHandle(p, { create: true });
        const file = await dir.getFileHandle(parts[parts.length - 1], { create: true });
        const w = await (file as unknown as { createWritable(): Promise<{ write(d: BufferSource): Promise<void>; close(): Promise<void> }> }).createWritable();
        await w.write(bytes as BufferSource);
        await w.close();
        return { result: "written", folder };
    } catch (e) {
        return { result: "failed", folder, error: String((e as Error).message || e) };
    }
}

// ---------------------------------------------------------------------------- the last folder

const DB = "ras-web-folders";
const STORE = "folders";
const LAST = "last";

function db(): Promise<IDBDatabase> {
    return new Promise((resolve, reject) => {
        const open = indexedDB.open(DB, 1);
        open.onupgradeneeded = () => open.result.createObjectStore(STORE);
        open.onsuccess = () => resolve(open.result);
        open.onerror = () => reject(open.error);
    });
}

/** Remembers the folder chosen (for the next folder dialog, in this or a later visit). */
export async function remember(handle: FileSystemDirectoryHandle) {
    try {
        const d = await db();
        await new Promise<void>((resolve, reject) => {
            const tx = d.transaction(STORE, "readwrite");
            tx.objectStore(STORE).put(handle, LAST);
            tx.oncomplete = () => resolve();
            tx.onerror = () => reject(tx.error);
        });
        d.close();
    } catch {
        // (Not remembered: chosen again with the picker.)
    }
}

/** The folder chosen last, or null. */
export async function lastFolder(): Promise<FileSystemDirectoryHandle | null> {
    try {
        const d = await db();
        const got = await new Promise<unknown>((resolve, reject) => {
            const req = d.transaction(STORE, "readonly").objectStore(STORE).get(LAST);
            req.onsuccess = () => resolve(req.result);
            req.onerror = () => reject(req.error);
        });
        d.close();
        return got && typeof (got as FileSystemDirectoryHandle).getDirectoryHandle === "function" ? (got as FileSystemDirectoryHandle) : null;
    } catch {
        return null;
    }
}
